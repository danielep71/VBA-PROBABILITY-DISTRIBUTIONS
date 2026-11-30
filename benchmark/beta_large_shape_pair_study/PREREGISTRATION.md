# #495: the incomplete beta at large shapes as pairs of Doubles — registration, 2026-11-30

Written before any VBA of the rule. No file under `src/` changes in the
commit that holds this text.

## The defect

On the floor grid of #493 as committed today the library is inferior to
Excel by more than 1E-13 at 16 points of the Beta, Binomial and F cumulative
and survival functions, all with `A + B` of 1E6 or more; the worst is
1.1E-11 at `Beta_Survival(0.500003535533906; 1E10; 1E10)`. (Seven more
points above 1E-13 are of `NormalStandard_InverseCumulativeFast`, a declared
approximation; they are not of this issue.)

## The diagnosis

In the model, at nine of those points, against 45-digit values:

| Point | Error | Prefactor | Fraction |
| --- | ---: | ---: | ---: |
| `Beta(0.5; 1E6; 1E6)` | 2.2E-13 | 3.8E-16 | 2.2E-13 |
| `F(1; 1E8; 1E8)` | 2.9E-12 | 6.3E-16 | 2.9E-12 |
| `Binomial(5E5; 1E6; 0.5)` | 3.4E-13 | 1.8E-15 | 3.4E-13 |
| `Binomial survival(9002846; 1E7; 0.9)` | 4.4E-13 | 1.4E-13 | 3.0E-13 |
| `Beta(0.500003535533906; 1E10; 1E10)` | 3.6E-13 | 2.6E-12 | 6.6E-13 |

- **The continued fraction in one Double stagnates.** Its increment rounds
  to one while the fraction is still short of its limit: 513 steps where the
  fraction at 45 digits takes 889. It is rounding, not truncation: with the
  stopping bound at 1E-17 instead of 3E-14 the error does not move.
- **Away from the centre the prefactor counts too**: it is taken at arguments
  rounded to one Double each, and the shape multiplies that rounding.

On a map of 125 points (`A + B` from 1E3 to 1E8, three balances, from -6 to
+6 standard deviations) the worst error of today is 4E-14 at 1E3, 1E-13 at
1E4, 2E-13 at 1E5, 1E-12 at 1E6, 3E-12 at 1E7 and 2E-11 at 1E8, and it is
not confined to the centre.

## The rule

**R1.** A new procedure takes `X` and `Y` as pairs of Doubles; takes the
logarithm of the prefactor `X^A Y^B / Beta(A, B)` as a pair from
`PROB_TryBetaCorePair` (#501, unchanged); below the mean returns
`Exp(high) * (1 + low) * CF(A, B; X) / A`, and from the mean
`1 - Exp(high) * (1 + low) * CF(B, A; Y) / B`, with `CF` from
`PROB_TryBetaContinuedFractionPair` (#35, unchanged) at the pair argument.

**R2.** `PROB_TryBetaRegularized` takes it where `A + B >= 1E5` and both
arguments are strictly between zero and one. It takes the smaller of `X` and
`Y` as given and forms the other as one minus it, exactly, as a pair. This
is right whichever of the two the caller was given: one minus a Double of at
least one half is a Double, so if the larger was the given one the smaller is
its exact complement already.

**R3.** A new procedure forms `r = X d1 / d2`, `U = r / (1 + r)` and
`V = 1 / (1 + r)` as pairs, as the F density of #501 does, and calls R1.
`K_STATS_F_Cumulative` and `K_STATS_F_Survival` take it where
`(d1 + d2) / 2 >= 1E5`, before they form the two arguments through an
exponential.

**R4. Where the rule does not apply.** For `A + B < 1E5`, and where a pair
procedure returns FALSE (an argument or a shape outside 1E-100 to 1E+100, a
deviance without a pair, a fraction that does not converge), the route is
that of today.

The threshold is a decision taken on the map: 1E5 is where the model of
today first passes 1E-13. Below it the points between 1E-14 and 1E-13 stay
recorded against #494.

## What calls the changed procedures

Found by scanning every procedure of every module for the names:

| Procedure | Called by |
| --- | --- |
| `PROB_TryBetaRegularized` | `K_STATS_Beta_Cumulative`, `K_STATS_Beta_Survival`, `PROB_DS_TryBinomialCDF`, `PROB_DS_TryBinomialSF`, `PROB_DS_TryNegativeBinomialCDF`, `PROB_DS_TryNegativeBinomialSF`, `K_STATS_F_Cumulative`, `K_STATS_F_Survival`, `PROB_TryBetaInvRegularized`, `PROB_TryStudentTTail` |
| the four Binomial and Negative Binomial kernels | their public cumulative and survival, `PROB_DS_TryFamilyTail` and the two `Qualifies` procedures of the discrete inverses |
| `PROB_TryBetaInvRegularized` | `K_STATS_Beta_InverseCumulative`, `K_STATS_F_InverseCumulative`, `PROB_TF_TryStudentTInvTailSmallDF` |

So at `A + B >= 1E5` the rule changes the cumulative and survival of the
Beta, F, Binomial, Negative Binomial and Geometric distributions, and their
inverses where they evaluate the incomplete beta there.
`PROB_TryStudentTTail` reaches `PROB_TryBetaRegularized` only below df = 1E5,
where `A + B` is below 5E4 + 1: the Student t does not change.
`PROB_TryBetaTailsPair` and `PROB_TryBetaLowerNearOne` keep their code.

## Development evidence

`ls_model.py` evaluates the rule in plain binary64, on the Beta core of
`../density_pair_study` and the pair fraction of
`../f_inverse_large_df_study/fix_comparison`. Without the rule it is
`../beta_balanced_survival/beta_route_model.py`. It is not bit-faithful to
Excel: at `F(1; 1E8; 1E8)` it returns 2.9E-12 where Excel measured 7.8E-13.
Its figures bound the rule without predicting observations.

On the map of 125 points the rule is within 1.5E-15. On 120 random F points
(df from 1E5 to 1E8 each) today is 2.7E-11 at worst with 66 above 1E-13, and
the rule is within 2E-15. With the fraction alone as a pair and the prefactor
of today, the two points of the table where the prefactor counts stay at
1.4E-13 and 4.8E-13: the rule needs both.

The 16 floor-grid points of the issue are development evidence: they were
seen in Excel before this rule was written.

The model was run on the holdout points before this registration
(`ls_study.py --model`): Beta, 70 points, today worst 6.5E-12 with 23 above
1E-13, rule worst 1.1E-15; Binomial, 56 points, 1.2E-12 with 22, rule
1.2E-15; Negative Binomial, 28 points, 2.3E-12 with 12, rule 1.1E-15; F, 42
points, 5.1E-11 with 24, rule 2.8E-16. The points are not untouched for the
model. They are untouched for Excel. The inverses have no model here.

The pair fraction takes from about 50 steps six standard deviations out to
3,100 at the centre with `A + B` = 1E8, each in pair arithmetic. The cost
per call is not measured here.

## The references

`mp.betainc` does not converge at these shapes. Every shape of the holdout
is an integer, and the reference is the Binomial tail
`I_x(a, b) = P(Bin(a + b - 1, x) >= a)`, summed term by term from its
boundary at 50 digits (`ls_reference.py`): no quadrature and no
hypergeometric function. It agrees with `mp.betainc` at small shapes and
with the continued fraction at 50 digits at large ones to better than
1E-35 (`test_ls.py`). A quantile is the root of that tail, taken on its
logarithm and checked to 35 digits.

## The rows

`ls_study.py --build` writes 214 points, 277 rows, in the format of the
Excel floor grid. Points are at -5.5, -2.5, -0.7, 0.2, 1.3, 3.4 and 6.1
standard deviations from the mean.

| Points | Class | What they hold |
| ---: | --- | --- |
| 70 | `bt` | `Beta_Cumulative` and `_Survival` at five shape pairs, `A + B` from 120000 to 1E8 |
| 56 | `bn` | `Binomial_Cumulative` and `_Survival` at four `(n, p)`, n from 250000 to 1E8 |
| 28 | `nb` | `NegativeBinomial_Cumulative` and `_Survival` at two `(r, p)` |
| 42 | `fd` | `F_Cumulative` and `_Survival` at three `(d1, d2)`, from 2E5 to 8E7 |
| 12 | `in` | `Beta_InverseCumulative` and `F_InverseCumulative` at p = 0.01, 0.5 and 0.975 |
| 6 | `ed` | `Beta_Cumulative` and `Binomial_Cumulative` with `A + B` below 1E5, where the rule does not answer |

No point is in the floor grid or in an earlier holdout.

Before the candidate is written, the grid is exported once from the source
of today. `ls_study.py --freeze-before` keeps those verdicts, the errors of
the 16 points of the issue, and the verdicts of the floor grid and of the
holdouts of #175, #498, #501, #496, #504 and #365 as committed, in
`ls_before.json`.

## Acceptance rules

`ls_study.py --check` implements them on the exported grids.

| Id | Rule |
| --- | --- |
| L1 | Every `bt`, `bn`, `nb` and `fd` point is within **1E-14** of the reference |
| L2 | No such point is inferior to Excel; every row holds an observation and no library value is an error |
| L3 | Each of the 16 floor-grid points of the issue is within **1E-14** |
| L4 | Every `in` point is within **1E-12** of the reference and is not newly inferior to Excel |
| L5 | No `ed` observation changes |
| L6 | In the floor grid of #493 and in the holdouts of #175, #498, #501, #496, #504 and #365, no point is newly inferior to Excel with a library error above **3E-14**, and no more points are inferior than before |

Also required in the same wave: the full Excel regression, with the
assertions this pull request adds for the rule; the strict accuracy gate on
the main grid and the consolidated holdout with no contract changed; and the
whole evidence suite, run before the wave is dispatched.

The wave exports no frozen study grid.

## Predictions

1. L1 to L6 hold.
2. The worst `bt`, `bn`, `nb` or `fd` error is below 5E-15; before the rule
   it is above 1E-12.
3. Before the rule at least 60 of the 196 forward points are inferior to
   Excel; after it, none.
4. The 16 points of the issue are within 5E-15.
5. Every `in` point is within 1E-13 before and after. This is the least
   certain: the inverses have no model here.
6. Outside the cumulative, survival and inverse functions of the Beta, F,
   Binomial, Negative Binomial and Geometric distributions no observation of
   any exported grid changes; among those, only rows with `A + B >= 1E5`.
   No discrete inverse observation changes.
7. Excel is itself above 1E-13 at some of the holdout points: at 10 or more
   of the 196.

## Rejection policy

A failure of L1 to L6, of the regression or of the gate rejects the rule. The
bounds are not retuned and the result is recorded.

## What this does not address

- `A + B` below 1E5.
- The discrete inverses have no point in the holdout: they are judged by the
  rows of the committed grids and by the regression.
- The cost per call of the pair route, which is measured before the release.
  An expansion with the error function about the mean (Temme) would cost
  less at the centre; it is not measured here and is not part of this rule.
- Non-integer shapes are not in the holdout, because the reference is a
  Binomial tail; the rule does not depend on the shapes being integers.

## Amendment 1, 2026-11-30: the points beyond the Binomial cap

Made after the export of the source of before (Excel run 46477459074,
evidence `c626edf`) and before any VBA of the rule.

The library accepts at most 1E7 trials in the Binomial functions
(`PROB_DS_MAX_BINOMIAL_KERNEL_N`) and returns an error beyond. Two of the
four `(n, p)` of the registered `bn` class, n = 4E7 and n = 1E8, are beyond
it: at their 28 points the library returned an error, as documented, and
Excel a number. The registration overlooked the cap. Rule L2 would have
rejected any candidate on those points, whatever it did.

The 28 points become a class of their own, `cp`. The `bn` class holds the
other 28, with n = 250000 and n = 3000000; the Binomial functions at
n = 1E7 are judged by rule L3, on the points of the issue. Rule L5 gains a
clause: the library still refuses every `cp` point. No point, formula,
reference or observation changes; only the class in the key of those rows.

The count of prediction 3 is read on the 168 points that remain judged: at
least 60 of them inferior to Excel before the rule. Nothing else of the
registration changes. The cap itself is not a subject of this issue.
