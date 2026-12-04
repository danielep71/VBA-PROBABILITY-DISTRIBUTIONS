# #518: the Beta inverse at small shapes — registration, 2026-12-04

Written before any VBA of the rule. No file under `src/` changes in the commit
that holds this text.

## The defect

Measured in Excel on the 160 points of the study holdout
(`../beta_inverse_tiny_shape_study/`, run 47311634223): the library is behind
`BETA.INV` above 1E-12 at 44 points, worst 9.9E-11 against 3.3E-12. The study
found three causes in the forward function the inverse drives to zero
(`PROB_TryBetaTailsPair`), at shapes whose sum is small:

1. the factor x^a y^b / B(a, b) is exp(a log x + b log y - LogBeta(a, b)), and
   LogBeta is the sum of three LogGamma terms near 10 that cancel: a constant
   bias of several units of p;
2. the continued fraction in binary64 adds a noise of a few units;
3. the tail the residual matches is computed as the complement of the other
   one whenever the fraction's convergence rule (x against the mean) picks the
   other: where that tail is small, the subtraction loses its bits.

## The rule

Both parts apply only where **A + B <= 0.25** (`PROB_LG1P_SERIES_MAX`), with
A and B the shapes `PROB_TryBetaTailsPair` receives. Elsewhere nothing changes.

**R1, the factor.** `PROB_TryBetaTailsPair` forms the factor of the branch it
computes as

    exp(A log X + B log Y + L(A + B) - L(A) - L(B)) * T / (A + B),
    L(z) = log Gamma(1 + z) (PROB_TryLogGamma1p),

T being B when the lower tail is computed directly and A when the upper one
is, since 1 / (A B(A, B)) = B / (A + B) * Gamma(1 + A + B) / (Gamma(1 + A) Gamma(1 + B)).
The continued fraction is unchanged; so is the factor when A + B > 0.25.

**R2, the matched tail.** `PROB_TryBetaInvResidual` asks
`PROB_TryBetaTailsPair` for the tail it matches, computed directly: the lower
tail when it matches the lower one, the upper when it matches the upper,
whatever side of the mean U is. `PROB_TryBetaTailsPair` gains an optional
argument that forces the branch; without it, it behaves as today.

Both rules hold in the binary64 path and in the pair path of
`PROB_TryBetaTailsPair`.

## What calls the changed procedures

Scanned by name in every module:

| Procedure | Called by | Shapes it passes | Reached by the rule |
| --- | --- | --- | --- |
| `PROB_TryBetaTailsPair` | `PROB_TryBetaInvResidual`; `PROB_TryBetaInvRegularized` (the evaluation at 1/2) | the inverse's | where A + B <= 0.25 |
| `PROB_TryBetaInvResidual` | `PROB_TryBetaInvRegularized` (ten calls) | the inverse's | same |
| `PROB_TryBetaInvRegularized` | `K_STATS_Beta_InverseCumulative`; `K_STATS_F_InverseCumulative` (d1/2, d2/2); `PROB_TF_TryStudentTInvTailSmallDF` (df/2, 1/2) | | Beta: a + b <= 0.25; F: d1 + d2 <= 0.5; Student t: never (B = 1/2) |

`F.INV` truncates the degrees of freedom to integers, so the F inverse at
d1 + d2 <= 0.5 has no Excel counterpart; it is covered by K4 below.

## Development evidence

`source_model.py` of the study ports the source; its variant C3 is this rule.
On the study holdout (160 points, a and b in [1E-5, 1E-1]): E median 0.52,
E max 20.2, relative error at most 5.7E-12, against 4.80, 13437 and 8.2E-11
for the source; at the 44 points where the library is behind `BETA.INV` in
Excel, C3 is not behind it at any. That holdout shaped the rule and is not a
test of it.

## The fresh holdout

`build.py`, seed 51801: 200 points, a and b log-uniform in [1E-5, 0.125], q0
uniform in [0.02, 0.98], p = I_q0(a, b) rounded to a Double, references at 100
digits. Grid `../excel_function_map/beta_inverse_small_shape_fix_grid.csv`,
study export `xbi_fix`, exact arguments through cells. Written in this commit,
before the candidate.

## Acceptance rules

Judged on the export of the candidate by `judge.py`. E is the error of x in
units in the last place of p (the study's measure).

| Id | Rule |
| --- | --- |
| K1 | No point of the fresh holdout where the library is behind `BETA.INV` above 1E-12 |
| K2 | Every point of the fresh holdout within E <= 50 |
| K3 | On the 160 points of the study holdout, no point behind `BETA.INV` above 1E-12 (44 today) |
| K4 | In every other exported grid, every changed observation is a Beta or F inverse row with shape sum at most 0.25, within 1E-12 of its reference or nearer to it than before; the floor grid has no newly inferior point |
| K5 | The full Excel regression passes, and the strict accuracy gate with no contract changed |

## Predictions

From `predict.py` (`predictions.json`): the source (S) and the rule (C3) in
Python on the fresh holdout, before any Excel measurement of it. Two points
(f148, f171) settle on the pair loop of #359, which the model does not port;
the numbers below are over the other 198.

| | E median | E max | Points with E > 50 | Relative error max |
| --- | ---: | ---: | ---: | ---: |
| S, model | 6.48 | 24343 | 29 | 1.9E-10 |
| C3, model | 0.76 | 36.0 | 0 | 2.0E-11 |

1. K1 to K5 hold.
2. On the fresh holdout, the library's E median is below 1 and its E max
   below 50.
3. Its relative error is at most 3E-11.
4. On the study holdout no point is behind `BETA.INV` above 1E-12 (the model:
   none of the 44).
5. Outside a + b <= 0.25 no observation of any exported grid changes.
6. Per call, in the model: about as many forward evaluations (20.6 against
   23.1), half the `Log` calls (78 against 157) and two thirds more fraction
   terms (228 against 136). The time in Excel is not predicted.

The point most at risk for K1 is the one with the largest relative error:
the model leaves 2.0E-11 there, and K1 holds only if `BETA.INV` is not more
accurate at it. That is not known before the export.

## Rejection policy

A failure of K1 to K5 rejects the rule. The thresholds are not retuned; the
result is recorded.

## What this does not address

- The cost per call in Excel: R2 evaluates the fraction beyond its mean, where
  it needs more terms. `predict.py` counts the operations; Excel times are not
  measured in this registration.
- Shapes whose sum exceeds 0.25, and the forward functions
  (`K_STATS_Beta_Cumulative` and the others use `PROB_TryBetaRegularized`, not
  changed).
- The binary64 fraction's own noise: it stays.
