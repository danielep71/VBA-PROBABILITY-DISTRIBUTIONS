# #626: the incomplete beta below A + B = 1E5 — registration, 2027-01-02

Written before any VBA of the library and before any Excel measurement of
the candidates. No file under `src/` changes in the commit that holds this
text.

## The defect

`Beta_Cumulative` and `Beta_Survival` publish 1E-13 relative for balanced
shapes (`min(shape) / max(shape) >= 0.1`). By the Python port of the route
they pass it:

- next to the change of orientation `X = (A + 1) / (A + B + 2)`, from
  `A + B` of about 2E4: up to 3.8E-13 (#626);
- in the tails, from `A + B` of a few tens where the value is near 1E-300,
  and from a few thousand where it is near 1E-16: 10 of the 30 points of
  `regression_cases.json`, all below `A + B` = 1E4 and above 1E-24, up to
  1.63E-13, with five steps backwards between adjacent arguments.

## The two causes

`I_X(A, B) = F * C`, with `F = X^A Y^B / Beta(A, B)`, `Y = 1 - X` and `C` a
continued fraction.

**The fraction.** The fraction in use (NIST DLMF 8.17(v), evaluated by
Lentz's method) begins with `1 - (A + B) X / (A + 1)`. At the change of
orientation that difference is about `1 / (A + 2)`: its rounding error is
multiplied by about `A`, and later steps undo only part of it.

**The factor.** `F` is taken as `Exp` of Loader's form,
`-bd0(A, N X) - bd0(B, N Y)` and small terms, with `N = A + B` and
`bd0(a, m) = a Log(a / m) + m - a`. Three things are lost:

- `N`, `N X` and `N Y` are rounded to one Double each. Since
  `d bd0(a, m) / dm = 1 - a / m`, a relative error `e` of `m` moves the
  logarithm by `(m - a) e`;
- where `|a - m| >= 0.1 (a + m)` the deviance is taken from its definition,
  a difference of terms several times its size;
- the sum is rounded at the size of the logarithm `L`, so `Exp` has a
  relative error of about `|L|` units of rounding, whatever comes before.

The last cannot be repaired in one Double; the others can.

## The candidates

| Name | Factor | Fraction |
| --- | --- | --- |
| `old` | of today | of today |
| `fraction` | of today | new, recurrence |
| `factor` | careful | of today |
| `both` | careful | new, recurrence |
| `lentz` | careful | new, Lentz's form |
| `pair` | a pair of Doubles | new, recurrence |

**The new fraction** is that of A. R. DiDonato and A. H. Morris, "Algorithm
708: significant digit computation of the incomplete beta function ratios",
ACM Transactions on Mathematical Software 18 (1992) 360-373. With
`lambda = A - (A + B) X`, `I_X(A, B) = F / (b1 + a2 / (b2 + a3 / (b3 + ...)))`:

    b1      = A (lambda + 1) / (A + 1)
    a(n+1)  = (A + n - 1) (A + B + n - 1) n (B - n) X^2 / (A + 2n - 1)^2
    b(n+1)  = n + n (B - n) X / (A + 2n - 1)
                + (A + n) (lambda + 1 + n (1 + Y)) / (A + 2n + 1)

It is used for `X` below the change of orientation, where
`lambda + 1 > 0`; above it the two shapes and the two arguments change
places and `lambda` changes sign. All the cancellation is in `lambda`, which
is formed from `N X` with its rounding error. The code is written from these
coefficients, not from a published implementation.

**The careful factor** takes the smaller of `X` and `Y` as given and the
other as one minus it, exactly; forms `N`, `N X` and `N Y` with their
rounding errors; adds `(1 - a / m)` times the error of each mean; takes the
deviance from its series up to `|a - m| = 0.5 (a + m)`; and exponentiates
the large and the small part of the logarithm apart.

**The pair factor** is the one the Beta density already has (#501).

Alternatives not taken further, and why:

- loosening the contract to 1E-12: it describes the loss instead of
  removing it, and the order of adjacent values stays wrong;
- lowering `PROB_IBETA_PAIR_MIN_SHAPE` (#495): about 200 times the cost, for
  every argument, where a pair is needed only in the far tails;
- the thresholds of #513 (`|L| >= 60` or a shape of 1E4): they were measured
  for densities, whose factor is the one of today;
- an accuracy parameter: no public interface changes.

## Development evidence

On 15,376 random arguments with `A + B` below 1E5, balanced or not, in the
model, which is not bit-faithful to Excel (worst relative error):

| `abs(L)` | `old` | `fraction` | `factor` | `both` | `pair` |
| --- | ---: | ---: | ---: | ---: | ---: |
| below 20 | 3.3E-12 | 1.4E-13 | 2.5E-12 | 1.2E-14 | 1.3E-14 |
| 20 to 60 | 4.3E-13 | 1.8E-13 | 4.3E-13 | 2.5E-14 | 3.0E-15 |
| 60 to 100 | 3.0E-13 | 3.0E-13 | 2.0E-13 | 5.3E-14 | 2.7E-15 |
| 100 to 700 | 9.5E-13 | 9.5E-13 | 3.9E-13 | 3.9E-13 | 2.8E-15 |

Neither correction is enough alone. On the 30 additional points the new
fraction alone leaves 9 above 1E-13 and four backward steps; the careful
factor leaves none.

## The choice, made from the first wave

`bf_study.py --select` implements it on the values and times measured in
Excel on the source of before. Nothing else enters it, and the holdout is
not read.

1. **Form of the fraction**: the recurrence, unless Lentz's form takes less
   than 0.95 of its time at the median ordinary row and is nowhere more than
   twice less accurate.
2. **`L*`**: the largest of 150, 100, 80, 60 and 40 such that every point of
   the variant grid with `abs(L) < L*` is within **5E-14**, half the
   guarantee, with the careful factor. From `L*` the factor is a pair.
3. **`N*`**: the largest of 1000, 300 and 100 such that the route of today
   is within 5E-14 at every point with `A + B < N*` and `abs(L) < L*`. Below
   both, the route of today stays. If the new route takes at most 1.1 times
   the time of today at every ordinary row, `N*` is zero and the new route
   answers everywhere, which leaves one seam less.

Where the careful factor declines (a mean below 1E-290) or one shape is
below 1/2 with `A + B` below 1000, the route of today answers; where the
pair factor declines, the careful factor.

If no `L*` qualifies, the candidate is rejected and the issue is replanned.

## The points

| Class | Points | What they hold |
| --- | ---: | --- |
| `cal` | 255 | calibration: eight sizes of `A + B` from 3 to 9.9E4, eight sizes of `abs(L)`, balanced and not; seed 6261 |
| `iss` | 14 | the points of the issue |
| `reg` | 30 | `regression_cases.json`; selected on the route of before, so never a holdout |
| `adj` | 280 | 28 runs of five adjacent Doubles, both tails: at the change of orientation, at the end of the deviance series, at `abs(L)` of 60 and 100 |
| holdout | 168 | public Beta, F, Student t, Binomial and Negative binomial functions, and the Beta and F inverses; seed 6262, in no earlier holdout |

References are 50-digit values; those of `reg` are Binomial sums (NIST DLMF
8.17.5) at 100 digits, recomputed here from exact binomial coefficients with
agreement better than 1E-33.

## Acceptance rules for the candidate

`bf_study.py --check` implements them on the second wave.

| Id | Rule |
| --- | --- |
| B1 | Every Beta point of the variant grid and of the holdout is within **1E-13** |
| B2 | In each other forward class of the holdout (F, Student t, Binomial, Negative binomial) the worst error is at most 1.1 times the worst before, or 3.3E-14 |
| B3 | Every row holds a number, and no holdout point is newly inferior to Excel with an error above 3E-14 |
| B4 | In the runs of adjacent Doubles no step goes backwards by more than 2E-14 relative, and `P + Q` is within 2E-15 of one |
| B5 | In the floor grid and the ten earlier holdouts every observation that changes is within 1E-13 or no less accurate than before, and none is newly inferior to Excel with an error above 3E-14 |
| B6 | Every ordinary and inverse row of the public cost grid takes at most 1.25 times its time before plus 1 microsecond; every far row at most 250 microseconds |

Also required: the full Excel regression, the strict accuracy gate with no
contract loosened, the property checks without the open finding of #626, the
floor check and the whole evidence suite.

B4 allows a backward step because the factor in one Double carries about
`abs(L)` units of rounding: two adjacent values can exchange order by that
much. The route of before goes backwards by up to 6E-14 on these runs.

## Predictions

1. `L*` is 100 and the recurrence is kept.
2. The new fraction takes less time per step than the one of today: two
   divisions a step against six.
3. B1 to B6 hold; the worst Beta error is below 6E-14.
4. The F class changes little: its error comes from the two arguments,
   formed before this routine.
5. Far rows take less than 200 microseconds.

## Rejection policy

A failure of B1 to B6, of the regression, of the gate or of the floor check
rejects the candidate. The thresholds are not retuned on the second wave.

## What this does not address

- `A + B` from 1E5, which the pair route of #495 serves and whose cost is
  #634. In the model the new fraction with an accurate factor stays within
  7.1E-15 at 160 points from 1E5 to 1E8, in up to 1,834 steps: recorded here
  for that issue, not used.
- The Student t tail beyond 16 (#365).
- The literal factor of shapes below 1/2.
