# Pre-registration: correction of the beta inverse tiny-tail regime (#361)

Written on the source of release/1.0.1 at baf05b8, before any candidate
code exists and before the holdout is exported.

## What the measurement found

[../beta_inverse_tiny_tail_regime/RESULTS.md](../beta_inverse_tiny_tail_regime/RESULTS.md),
Excel wave 48634104755 on 250 rows:

- **Legacy F rows** (old routine, probability within 2^-54 of zero, quantile
  above 1/2): public error up to 1.13E-8, 45 rows above 1E-12. The old
  routine forms the small member as 1 - U, wrong by 2^-52 / Y.
- **19 convergence failures**, all at p = 1E-200 or 1E-300, on both paths.
- **One runtime fault** (row b097: Beta, p = 1E-15, shapes 1E12 and 2), on
  the new path.

## Cause of the failures (binary64 model)

`benchmark/f_inverse_large_df_study/fix_comparison/vba_order_model.py`, the
binary64 model of the old loop, reproduces 14 of the 15 legacy failures of
the regime grid, and one more (b018) that Excel does not fail. On f039
(shapes 1E4 and 1, p = 1E-300) the seed is already the root, the Newton step
from it is rejected by the bracket test and replaced by a bisection to
0.967, and from there Newton on I_U, which behaves like U^Sa, moves left by
about U / Sa per step: 330 steps where 200 are allowed. The new path's loops
share the step rule and fail the same way (b006, b007, f011 to f025).

## Candidate

Three rules in `PROB_TryBetaInvRegularized` and nowhere else.

- **R1, rescue.** Where the safeguarded Newton loop ends without settling,
  instead of returning the failure, a second loop starts from the same seed
  with a fresh bracket. Its step is Newton on the logarithm of the matched
  tail F (lower tail, or upper tail): step = ln(F / T) * F / f, with T the
  target and f the density, signed so the residual still grows with U, while
  F is outside [T / 2, 2 T]; the plain Newton step otherwise. A step of at
  most 2^-52 times U settles before the bracket test, not after it. The
  residual is evaluated as in the loop that failed (binary64 forward on the
  old path, the pair residual on the new one). Only a call that fails today
  reaches R1, so every call that converges today is unchanged by R1.
- **R2, reorientation.** Where the old routine answers because the solved
  member's lower-tail target rounds to one (not because the evaluation at 1/2
  failed), and it settles, 1 - U becomes the seed of the #35 path in the #35
  orientation: the small member, solved on its upper tail with target p.
  The #35 loops then run as they do on any other call (binary64 loop, pair
  loop, R1, polish where it applies). If that fails, the old routine's
  answer is returned, so R2 never makes a call fail.
- **R3, runtime fault.** Not designed yet: the cause of b097 is unknown. The
  baseline wave records the error number and description of every runtime
  fault (kind diag rows). If a rule is needed, it is added to this file in a
  dated addendum before the candidate wave, and judged on the diag rows and
  on H3 only.

## Holdout

`beta_inverse_tiny_tail_holdout_grid.csv`, 167 rows from `build_grid.py`,
written with this file. It shares no shape pair with the regime grid:

- beta: 8 shape pairs x (7 probabilities from 1E-18 to 1E-307 + 2 controls)
  = 72 rows, 53 predicted legacy;
- f: 5 x 3 degrees of freedom x (5 probabilities + 1 control) = 90 rows, 66
  predicted legacy;
- diag: 5 rows around b097, never judged.

It is exported by `M_STATS_PROBDIST_BTH.bas` (study export `bth_holdout`),
which records a runtime fault as `ERROR <number> <description>`.

## Waves

1. **Baseline**: this registration, unchanged source. Exports the holdout,
   the regime grid and every grid of the last full wave.
2. **Candidate**: R1, R2 (and R3 if added). Same exports.

## Criteria (judge.py, on the candidate wave)

- **H1**: every holdout and regime row returns OK from the pair and a value
  from the public function.
- **H2**: X, Y and the public result of each of those rows are within 1E-12
  of the 120-digit references.
- **H3**: every "new" row that was OK at the baseline returns the same bits.
- **H4**: the production holdout of #35 (`fip_holdout`, `fip_baseline`) is
  byte for byte unchanged.
- **H5** (from the wave, not judge.py): every other exported grid has 0
  changed rows except the timing grids, and the strict accuracy gate and the
  full Excel regression pass.

Accept if all five hold. Otherwise reject and record why; a revised
candidate needs a new holdout.

## Predictions

1. Baseline: the old loop fails to converge on 15 to 27 of the 119 legacy
   holdout rows (the model fails on 21).
2. Baseline: legacy holdout rows above 1E-12 in Y: at least 26 beta and 32 f
   (the floor of 1 - U).
3. Candidate: in the model, R1 settles every row the old loop fails, in at
   most 40 steps, with X within 3E-16.
4. Candidate: H1 to H5 hold.

## What this does not cover

- Cost: R1 adds a second loop only on calls that fail today; R2 adds the #35
  loops on legacy calls, which are rare.
- Student t, which reaches the pair routine only below 0.5 degrees of
  freedom.
- A complement within 2^-54 of zero, which no public function passes.

## Addendum — 2026-12-10, after the baseline wave, before the candidate wave

Baseline: wave 48650641390 on cc76bcd, evidence commit 31cebd2.

- **Prediction 1 held.** The old loop fails to converge on 21 of the 119
  legacy holdout rows: exactly the 21 the binary64 model fails. Five "new"
  rows also fail (b006, f004, f010, f015, f016).
- **Prediction 2, partly.** Among the legacy rows that return, 24 beta and
  25 f are above 1E-12 in Y (worst 5.3E-4 and 6.4E-9). The prediction
  counted the floor over all legacy rows, failures included (26 and 32).
- **The runtime fault is error 6, Overflow**, on d000 only (the b097
  point); its four neighbours return OK. In a binary64 simulation of the
  first loop the iterate reaches U = 7.8E-10, where the density is the
  smallest subnormal, 5E-324, and Residual / Density = 1E-15 / 5E-324
  overflows. The neighbours never reach such a point.
- **fip grids.** They were last exported at #35 (2026-11-14). At the
  baseline 39 and 57 of their rows differ from that export by units in the
  last place, through the changes accepted since (#359, #518; worst holdout
  error 3.22E-14 then, 3.24E-14 now). H4 compares the candidate with this
  baseline, as written.

Rules as implemented, replacing the text above where they differ:

- **R2** is a dedicated Newton loop (`PROB_BetaInvReorient`), not a rerun of
  the #35 loops: their evaluation failures exit the routine with FALSE,
  which would make a call fail where the old routine answered, against "R2
  never makes a call fail". From 1 - U, at most 8 Newton steps on the
  residual of `PROB_TryBetaInvResidual` (upper tail, target p), with the
  step of R1 (`PROB_TryBetaInvStep`) and the density through
  `PROB_Log1p(-V)`; it settles on the first step of at most 2^-52 times
  the iterate. Any decline keeps the old answer. With the ideal upper tail
  in place of the pair residual, the model re-solves all 282 legacy rows of
  both grids in at most 5 steps, Y within 1.1E-16; without `PROB_Log1p` it
  declined 4 rows at shapes 1E15 (linear convergence from a density off by
  2 %).
- **R3**: in the binary64 loop and in the pair loop, where 0 < Density < 1
  and |Residual| > Density * PROB_DOUBLE_MAX, the density counts as zero and
  the step bisects. Only a call that raises today takes it; the simulation
  of d000 then settles on Y = 3.820764822985046E-11, the reference to 16
  digits. Judged on the diag rows (all five must return OK within 1E-12)
  and by H3.
