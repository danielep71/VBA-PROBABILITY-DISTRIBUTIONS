# #518: the Beta inverse at small shapes — study plan, 2026-12-03

Written before the holdout is evaluated. No file under `src/` changes.

## The point

`K_STATS_Beta_InverseCumulative(p; 0.0002; 3E-05)` at p = 0.1304282572233576
(holdout row 553): library 6.67E-12 and `BETA.INV` 6.48E-12 relative to the
root at 100 digits, q = 0.437812999947881851287577538241. One unit in the last
place of p moves q by 5.98E-13 relative: the best a Double can do is about
3E-13.

## Diagnosis before the plan (development, `source_model.py`)

At this point `PROB_TryBetaInvRegularized` returns from its binary64 loop
(#359): Newton on I_U(a, b) - p from `PROB_TryBetaTailsPair` with
`Binary64 = True`, then the best of the settled Double and its two neighbours.
The returned U is where that residual crosses zero, so its error is the error
of the forward function there divided by the density.

Over the 121 Doubles around q, in units in the last place of p:

| Part of I_x(a, b) | Mean | Std | Max abs |
| --- | ---: | ---: | ---: |
| Forward function as the source forms it | -7.73 | 2.61 | 12.01 |
| Its factor x^a y^b / (a B(a, b)) alone | -7.85 | 0.00 | 7.86 |
| Its binary64 continued fraction alone | 0.08 | 2.53 | 5.45 |
| Forward function with the small-shape factor (C1) | 0.00 | 2.67 | 6.00 |

The factor is formed as exp(a log x + b log y - LogBeta(a, b)), and LogBeta is
LogGamma(a) + LogGamma(b) - LogGamma(a + b) = 8.52 + 10.41 - 8.38: three terms
near 10 whose roundings survive the cancellation and enter the exponential.
That is a constant bias of 7.85 units, 4.7E-12 on q. The continued fraction,
stopped at 8.9E-16, adds a noise of about 2.5 units that varies from one Double
to the next.

`source_model.py` is a port of the source in plain binary64. It does not
reproduce the library's bits at these shapes: the root moves with any last-bit
difference of `Log` or `Exp`. It is judged on error statistics, not bits.

## Variants

- **S**: the source, as ported.
- **C1**: S with the factor of the incomplete beta written without the
  cancellation when a + b <= 0.25 (`PROB_LG1P_SERIES_MAX`):
  `b / (a + b) * exp(a log x + b log y + L(a + b) - L(a) - L(b))`,
  `L(z) = log Gamma(1 + z)` by `PROB_LogGamma1pSeries` (DiDonato and Morris,
  Algorithm 708). The upper branch exchanges a and b.
- **C2**: C1, then, where the root is ill-conditioned (sensitivity per unit
  of p above 1E-14, estimated from the density at the returned U), at most
  three Newton steps whose residual takes the continued fraction exactly. In
  Python the exact fraction is emulated with mpmath at 40 digits; in VBA it
  would be `PROB_TryBetaContinuedFractionPair`. C2 says what an accurate
  fraction buys; its VBA cost is not measured here.

## Points

- Development: the ten Beta inverse points of the Excel floor grid with both
  shapes below one (`development.csv`), with their Excel observations.
- Holdout: 160 points, seed 518, a and b log-uniform in [1E-5, 1E-1], q0
  uniform in [0.02, 0.98], p = I_q0(a, b) rounded to a Double
  (`build_holdout.py`, `holdout.csv`). The references are written in the same
  commit as this plan, before any variant is evaluated on them.

## Measures

For each point and variant: the relative error of x against q, and
E = |x - q| f(q) / ulp(p), the error of x in units in the last place of p
(the backward error the forward function would need to explain it). A point
a variant cannot answer (not modelled, or #NUM!) is counted apart.

## Rules and predictions

1. C1 removes the bias: over the holdout points with a + b <= 0.01, the median
   E of C1 is at most half the median E of S.
2. C1 never makes a point worse by more than 3 units of p (E).
3. C2 brings every modelled holdout point within 2 units of p (E <= 2).
4. On the point of #518, C1 is within 3E-12 and C2 within 1E-12.
5. Cost: C1 makes no more `Log` or `Exp` calls than S per forward evaluation.

A rule that fails is recorded, not retuned.

## Not done here

- Nothing is measured in Excel. The Excel observations of the holdout, the
  library's bits after a change in VBA, and the cost per call in Excel are
  the steps that follow (see `RESULT.md`).
