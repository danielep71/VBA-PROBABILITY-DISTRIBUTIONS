# #495: the incomplete beta at large shapes as pairs of Doubles — result, 2026-11-30

Registration `PREREGISTRATION.md` (`70659db`), with Amendment 1 (`d0eb964`).
The verdicts of before were frozen from Excel run 46477459074 (`c626edf`,
`d0eb964`). The candidate is `51ff4ff`, after a commit that only lays out
the two F functions it touches (`373769b`). Excel run 46486516286 (Excel
16.0 build 20723, 64-bit) compiled it and passed the regression, 3,088 of
3,088 assertions, eleven of them new for the rule. The export was judged on
the run's artifact before it was applied, then applied as `3f0672b`.

**Verdict: ACCEPTED.** L1 to L6 hold, and the strict accuracy gate passes on
the main grid and the consolidated holdout with no contract changed.

    python ls_study.py --check

## The rules

| Id | Rule | Outcome |
| --- | --- | --- |
| L1 | Every `bt`, `bn`, `nb` and `fd` point within 1E-14 | held: worst 1.1E-15 (`bt` 2.6E-12, `bn` 4.7E-13, `nb` 9.5E-13, `fd` 2.6E-11 before) |
| L2 | No such point inferior to Excel; every row a number, no library error | held: none of 168 (89 before: 32 `bt`, 15 `bn`, 11 `nb`, 31 `fd`) |
| L3 | The 16 floor-grid points of the issue within 1E-14 | held: worst 8.9E-16 (1.1E-11 before) |
| L4 | Every `in` point within 1E-12 and not newly inferior to Excel | held: no `in` observation changed; worst 9.9E-16, none inferior |
| L5 | No `ed` observation changes; the library still refuses every `cp` point | held: none of 6 changed; all 28 refused |
| L6 | No loss above 3E-14 and no more inferior points in the floor grid and the seven earlier holdouts | held: no newly inferior point anywhere; the floor grid goes from 53 inferior points to 24 |

## The predictions

| | Prediction | Outcome |
| --- | --- | --- |
| 1 | L1 to L6 hold | held |
| 2 | Worst forward error below 5E-15; above 1E-12 before | held: 1.1E-15; 2.6E-11 |
| 3 | At least 60 of the judged points inferior before; none after | held: 89 of 168; none |
| 4 | The 16 points of the issue within 5E-15 | held: 8.9E-16 |
| 5 | Every `in` point within 1E-13 before and after | held: 9.9E-16, unchanged |
| 6 | Only cumulative, survival and inverse rows of the five distributions with `A + B >= 1E5` change; no discrete inverse changes | held: see below |
| 7 | Excel above 1E-13 at 10 or more of the judged points | held: at 38 of 168 |

## What changed, grid by grid

Every changed row of every exported grid is a cumulative or survival row of
the Beta, F or Binomial distribution, or of the Negative Binomial in the
holdout, with `A + B` of 1E5 or more. No inverse observation changed in any
grid, continuous or discrete.

| Grid | Rows changed | Of which |
| --- | ---: | --- |
| holdout of #495 | 140 of 214 points | 58 `bt`, 23 `bn`, 23 `nb`, 36 `fd`; no error rose |
| main grid | 61 | 33 Binomial, 18 Beta, 10 F |
| floor grid of #493 | 55 points | 37 Binomial, 12 F, 6 Beta |
| consolidated holdout | 13 | 7 F, 4 Binomial, 2 Beta |
| older holdout; survival boundary; large-df grid; holdouts of #175, #498, #501, #496, #504, #365 | 0 | |

## Against Excel

On the 168 judged points Excel is above 1E-13 at 38 and above 1E-12 at 9;
the library is now the closer of the two at 130 and nowhere inferior. Before
the rule the library was above 1E-13 at 70 and above 1E-12 at 22. Excel's
worst, 1.1E-7 at `NegativeBinomial_Survival(560348; 5000000; 0.9)`, is of the
form `1 - NEGBINOM.DIST(...)`, a subtraction; Excel has no direct survival
there.

On the floor grid 29 dispositions were stale after the wave and are removed
from `floor_dispositions.json`: the 16 points of this issue and 13 that were
recorded against #494. It holds 17 points now, all against #494;
`floor_check.py` passes with 24 inferior points, those 17 and the seven of
`NormalStandard_InverseCumulativeFast`, which is disposed as a function.

The six `ed` points, below the threshold, are as before: three are inferior
to Excel, the worst at 1.3E-13 (`A + B` = 99998). They are not of this rule.

## Departures from the registration

1. **The points beyond the Binomial cap** (Amendment 1, before any VBA): 28
   points of the registered `bn` class have more trials than the library
   accepts. They became the class `cp`, judged only for the library still
   refusing them.
2. **A consequence the registration did not foresee.** The study of #163
   (`../beta_balanced_survival`) binds the text of `PROB_TryBetaRegularized`
   and compares its model with the committed Beta observations. As after
   #501, the model was ported after the wave: `beta_cumulative` and
   `beta_survival` take the pair route of this rule; `beta_regularized`
   keeps the source of before by default, for the studies of earlier
   sources, and takes it with `pair=True`. Measured again, the model returns
   Excel's Double at 239 of the 246 observations it evaluates and is within
   two units at the rest; the limit is two.
3. **The evidence suite before the wave.** It was run whole before the wave
   was dispatched, as the registration required; the two checks that failed
   then (the Excel record against the new assertion count, and the fixture
   of #163) are the two that the wave and departure 2 close.

## What the model got right and wrong

The model put the rule within 1.1E-15 (Beta), 1.2E-15 (Binomial), 1.1E-15
(Negative Binomial) and 2.8E-16 (F) on the holdout; Excel measured 1.1E-15,
8.9E-16, 1.1E-15 and 2.8E-16. For the source of before it gave 6.5E-12,
1.2E-12, 2.3E-12 and 5.1E-11 at worst, against 2.6E-12, 4.7E-13, 9.5E-13
and 2.6E-11 measured: two to three times too large, with the right order
between the classes. (Its Binomial figure of before was taken on the 56
registered points, the 28 beyond the cap included.)

## Not done here

- `A + B` below 1E5.
- No contract was tightened.
- The cost per call of the pair route is not measured. The fraction takes up
  to about 3,100 steps in pair arithmetic at the centre with `A + B` = 1E8;
  the cost is measured before the release, and the threshold and the target
  of the release are decided on that measure.
- The cap of 1E7 trials of the Binomial functions, beyond which Excel
  answers and the library does not.
