# #361: the Beta inverse where a probability is within 2^-54 of zero — registration

Written before any Excel export of this grid, on the source of
`release/1.0.1` at `bf96b5e`. This is a measurement, not a candidate: no
production code changes here.

## The regime

`PROB_TryBetaInvRegularized` solves for the member of the pair (x, 1 - x)
that is at most 1/2 (#35). Where the lower-tail target of that member rounds
to one, it runs the routine it had before #35: it solves for the member near
one, U, and forms the small one as 1 - U. Through the public functions this
happens when 1 - p rounds to one, that is p ≤ 2^-54, and the quantile is
above 1/2.

The small member is then wrong by up to about 2^-53 / (1 - x) relative. The
Beta inverse returns x and does not show it; the F inverse divides x by
1 - x and does.

## The grid

`beta_inverse_tiny_tail_grid.csv`, 250 rows, from `build_grid.py`:

- **beta**, 110 rows: shapes (100, 2), (1000, 1), (1E4, 0.5), (1E4, 3),
  (1E6, 1), (1E8, 0.5), (1E8, 3), (1E10, 1), (1E12, 2), (1E15, 1);
  p in {2^-54, 1E-17, 1E-20, 1E-30, 1E-50, 1E-100, 1E-200, 1E-300}, and the
  controls 2^-53, 1E-15 and 1E-12 just above the regime.
- **f**, 140 rows: d1 in {200, 2E4, 2E6, 2E8, 1E10}, d2 in {1, 2, 6, 20};
  p in {2^-54, 1E-20, 1E-50, 1E-100, 1E-300}, and the controls 2^-53 and
  1E-12.

`path` predicts, from 120-digit arithmetic, which routine answers:
"legacy" on 163 rows (75 beta, 88 f), "new" on 87.

Each row records, at the exact binary64 arguments:

- both members of `PROB_TryBetaInvRegularized` with the arguments the
  public function passes it, and whether it failed;
- the public `K_STATS_Beta_InverseCumulative` or
  `K_STATS_F_InverseCumulative`, or the worksheet error it returns.

References: x, 1 - x and the public quantile to 40 digits from 120-digit
arithmetic (`_ibeta.beta_invcdf`, bisection to 2^-230).

## Measures

For each kind and path, `analyze.py` reports the worst relative error of X,
of Y and of the public result, the number of pair failures and of worksheet
errors, and the number of public results above 1E-12, the inverse guarantee
of the accuracy tiers (#327).

The **floor of Y** is the error Y would have if the old routine returned the
correctly rounded member near one: no reconstruction through 1 - U does
better. On the legacy rows its worst is 1.2E-3 for beta (shapes (1E15, 1))
and 5.4E-9 for f (d1 = 1E10); it is above 1E-12 on 39 beta and 39 f rows.

## Predictions

1. On the legacy f rows, the worst public relative error is at least the
   floor of Y, 5.4E-9, and at least 39 of them are above 1E-12.
2. On the legacy beta rows, the public result (x) is within 1E-12 on every
   row: x is the member the old routine solves for.
3. On every "new" row, the public result is within 1E-12.
4. No prediction on the number of pair failures or worksheet errors in the
   regime: that is what #361 does not know.

## Decision rule

Fixed now, applied to the export as it comes back:

- **Correct** if any legacy row has a public result above 1E-12, a pair
  failure, or a worksheet error. The correction then needs its own
  registration, an untouched holdout and an Excel wave, and the rows already
  accepted must come back unchanged (#361, Scope).
- **Document** otherwise: the README and the known limitations state the
  regime and its measured error.

## What this does not measure

- The cost of the regime.
- Student t: it reaches the pair routine only below 0.5 degrees of freedom,
  where its targets do not round to one this way.
- A complement within 2^-54 of zero: no public function passes one.
