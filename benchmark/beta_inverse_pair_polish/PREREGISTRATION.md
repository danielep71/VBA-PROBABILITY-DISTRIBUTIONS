# #518, second attempt: the pair polish — registration, 2026-12-05

Written before any VBA of the rule, and **knowing the outcome of the first
attempt** (`../beta_inverse_small_shape_fix/RESULT.md`): its rule C3 was
rejected on 9 points within the binary64 noise of the residual. The rule below
was shaped on the first attempt's two holdouts (`DEVELOPMENT.md`); it is judged
on a new one. No file under `src/` changes in the commit that holds this text.

## The rule

For the shapes Sa, Sb of the member `PROB_TryBetaInvRegularized` solves for,
where **Sa + Sb <= 0.25** (`PROB_LG1P_SERIES_MAX`). Elsewhere nothing changes.

**R1 and R2**, as registered in the first attempt: the factor without the
`PROB_LogBeta` cancellation, and the matched tail computed directly, never as
the complement of the other one.

**R3, the polish.** After the loop that settles U (the binary64 loop or the
pair loop of #359):

1. The residual of the matched tail at U is evaluated in pair arithmetic:
   the factor exp(Sa log U + Sb log(1 - U) + L(Sa + Sb) - L(Sa) - L(Sb)) with
   L(z) = log Gamma(1 + z), times T / (Sa + Sb) (T the shape the branch
   multiplies by), times the continued fraction, each carried as a pair, and
   the target subtracted as a pair. New pieces: a pair `Exp`, the series of
   log Gamma(1 + z) with pair coefficients, and a pair fraction that returns
   its pair instead of rounding it.
2. Newton steps U <- U - r / density (the density in binary64) until a step
   returns U, at most 4.
3. U and its two adjacent Doubles are compared by the magnitude of that
   residual; the smallest is kept (a tie keeps U).
4. If a pair piece declines (a quantity out of its range), U from the loop is
   kept: the polish never makes the call fail.

The polish runs at every call in the region (decided 2026-12-05: no gate on
the sensitivity).

## What calls the changed procedures

As in the first attempt: `K_STATS_Beta_InverseCumulative` (a + b <= 0.25),
`K_STATS_F_InverseCumulative` (d1 + d2 <= 0.5, no Excel counterpart since
`F.INV` truncates the degrees of freedom), never the Student t inverse
(B = 1/2).

## The fresh holdout

`build.py`, seed 51802: 200 points drawn as the first attempt's (a and b
log-uniform in [1E-5, 0.125], q0 uniform in [0.02, 0.98], p = I_q0(a, b)
rounded to a Double, references at 100 digits). Grid
`../excel_function_map/beta_inverse_pair_polish_grid.csv`, study export
`xbi_pol`, exact arguments through cells.

The cost grid `../pair_route_cost/beta_inverse_cost_grid.csv` (study export
`xbc_cost`) times `K_STATS_Beta_InverseCumulative` at every tenth point of the
holdout (20) and the timing loop alone. Both grids are exported on the source
of before in the commit that follows this one, so that *before* is measured,
not modelled.

## Acceptance rules

Judged on the candidate's export by `judge.py`, before it is applied.

| Id | Rule |
| --- | --- |
| K1 | Fresh holdout: all 200 points answered on both sides; none where the library is behind `BETA.INV` above 1E-12 |
| K2 | Fresh holdout: at every point the library's value is the Double nearest the reference or one of its two neighbours |
| K3 | The 360 development points (study holdout, first attempt's holdout): all answered; none behind `BETA.INV` above 1E-12 |
| K4 | Every other exported grid: a changed observation is a Beta or F inverse row in the region, within 1E-12 of its reference or nearer than before; no newly inferior floor point |
| K5 | The full Excel regression passes, and the strict accuracy gate with no contract changed |
| K6 | Cost grid: the median over its 20 points of the time per call after over before, each net of the timing loop, at most 10; the largest at most 50 (decided 2026-12-05) |

## Predictions

From `predict.py` (`predictions.json`), the model in Python on the fresh
holdout; one point (g121) settles on the pair loop and is not modelled.

| | E median | E max | Points with E > 1 | Relative error max |
| --- | ---: | ---: | ---: | ---: |
| S, the source | 4.35 | 26537 | 144 | 2.2E-10 |
| C4, the rule | 0.00 | 0.49 | 0 | 1.6E-16 |

1. K1 to K6 hold.
2. On the fresh holdout the library returns the nearest Double at every point
   (K2 with no neighbour needed).
3. Five pair evaluations per call.
4. Outside Sa + Sb <= 0.25 no observation of any exported grid changes.
5. The time per call is not predicted. #359 measured the pair fraction at 6
   to 580 times the binary64 one; K6 can fail.

## Rejection policy

A failure of K1 to K6 rejects the rule. The thresholds are not retuned; the
result is recorded, as for the first attempt.

## What this does not address

- Shapes whose sum exceeds 0.25, and the forward functions.
- The seed of the inverse at small shapes (about 20 binary64 evaluations per
  call before the polish).
