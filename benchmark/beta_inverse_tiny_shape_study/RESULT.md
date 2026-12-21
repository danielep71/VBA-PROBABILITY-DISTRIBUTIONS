# #518: the Beta inverse at small shapes — result, 2026-12-03

Plan `PLAN.md` and references committed before the evaluation (`9d8627f`).
Everything below was run in Python against mpmath references at 100 digits.
**Nothing was measured in Excel**; the section *To do in Excel* lists what
must be.

    python build_holdout.py --check   # the 170 references, about 30 s
    python evaluate.py --check        # every number below, from results.json

## The point of #518, confirmed

At p = 0.1304282572233576 (bits `3FC0B1DF859FD204`), a = 0.0002, b = 3E-5:

| | Value | Relative error | E (units of p) |
| --- | --- | ---: | ---: |
| Reference, 100 digits | 0.437812999947881851287577538240561... | | |
| Library (Excel run 46955687925) | 0.43781299995080164 | 6.67E-12 | 11.15 |
| `BETA.INV` (same run) | 0.43781299995072104 | 6.48E-12 | 10.84 |
| Nearest Double to the reference | | 3.0E-17 | 0.02 |

One unit in the last place of p moves the root by 5.98E-13 relative, and
p/(q f(q)) = 2.8E3: the point is ill-conditioned, but the best Double is
within 1E-16. Both implementations miss it by about 11 units of p: what they
lose is in the forward function, which the inverse amplifies.

E = |x - q| f(q) / ulp(p) is the error of x expressed as the error of the
forward function that would explain it; E below 1 is the best the forward
function in binary64 allows.

## Diagnosis

The library returns from the binary64 loop of #359: Newton on I_U(a, b) - p
from `PROB_TryBetaTailsPair(..., Binary64 = True)`, then the best of the
settled Double and its two neighbours. Its root is where that residual crosses
zero. Over the 121 Doubles around q (`PLAN.md`), in units of p:

| Part of the forward function | Mean | Std | Max abs |
| --- | ---: | ---: | ---: |
| As the source forms it | -7.73 | 2.61 | 12.01 |
| Its factor x^a y^b / (a B(a, b)) alone | -7.85 | 0.00 | 7.86 |
| Its binary64 continued fraction alone | 0.08 | 2.53 | 5.45 |
| With the small-shape factor (C1) | 0.00 | 2.67 | 6.00 |

**First cause, a bias from the factor.** The factor is
exp(a log x + b log y - LogBeta(a, b)) with `PROB_LogBeta` =
LogGamma(a) + LogGamma(b) - LogGamma(a + b) = 8.52 + 10.41 - 8.38. Each
LogGamma is `PROB_LogGamma1pSeries(z) - Log(z)`, correct to its last bit, but
the three roundings at size 10 survive the cancellation and enter the
exponential: -7.85 units of p here, 4.7E-12 on q.

**Second cause, noise from the fraction.** The binary64 continued fraction,
stopped at 8.9E-16, varies by about 2.5 units of p from one Double to the next;
Newton settles where the noise crosses zero.

**Third cause, found on the holdout: a tail taken as a complement.** Where
b is much smaller than a and p lies near the plateau b/(a + b), the routine
solves for Y = 1 - x and matches its upper tail, about p. Below the mean
`PROB_TryBetaTailsPair` computes the lower tail directly and returns the upper
one as 1 minus it: at p = 0.0016 the subtraction loses about 9 bits. The tail
computed directly is chosen by the convergence rule of the fraction (x against
the mean), not by which tail is the small one. This produced the worst holdout
points by E: up to 13437 (h126), with relative errors up to 1.5E-11 (h154).
The largest relative error of S, 8.2E-11 (h111, E = 17), is a point of the
first two causes at a sensitivity of 4.8E-12 per unit of p.

## Variants

- **S**: the source, ported line by line (`source_model.py`).
- **C1** (planned): the factor without the cancellation when a + b <= 0.25,
  b/(a + b) exp(a log x + b log y + L(a + b) - L(a) - L(b)), L(z) = log
  Gamma(1 + z) from the existing series; this is the treatment of small shapes
  in DiDonato and Morris's Algorithm 708.
- **C2** (planned): C1, then up to three Newton steps with an exact fraction
  where the sensitivity exceeds 1E-14 per unit of p (mpmath stands in for the
  pair fraction of the source).
- **C3** (exploratory, added after the first evaluation, not planned): C1
  with the residual's matched tail computed directly, never as a complement.

## Results

Holdout, 160 points (a, b in [1E-5, 1E-1], seed 518):

| Variant | E median | E max | Points with E > 2 | Relative error max |
| --- | ---: | ---: | ---: | ---: |
| S | 4.80 | 13437 | 107 | 8.2E-11 |
| C1 | 1.10 | 2575 | 53 | 3.4E-11 |
| C2 | 0.51 | 2575 | 36 | 1.1E-11 |
| C3 (exploratory) | 0.52 | 20.2 | 35 | 5.7E-12 |
| Nearest Double | 0.00 | 0.31 | 0 | 1.0E-16 |

Development, the ten floor-grid points with both shapes below one, with the
Excel observations:

| Variant | E median | E max | Relative error max |
| --- | ---: | ---: | ---: |
| S (model) | 6.49 | 18.15 | 1.5E-11 |
| C1 | 1.67 | 6.92 | 1.8E-12 |
| C2 | 1.3 | 6.92 | 1.7E-12 |
| C3 | 1.89 | 6.92 | 2.2E-12 |
| Library, measured in Excel | 3.83 | 11.15 | 8.8E-12 |
| `BETA.INV`, measured in Excel | 2.15 | 11.86 | 1.3E-11 |

The model of the source does not reproduce the library's bits at these
shapes (at the point of #518 it lands at 8.1E-13, the library at 6.7E-12):
the root moves with any last-bit difference of `Log` or `Exp` between Python
and the VBA runtime, and with the noise of the fraction. S is a statistical
stand-in for the source, not a replica; its error distribution, not its
individual values, is what the comparison uses.

## The rules of the plan

| Rule | Outcome |
| --- | --- |
| 1. C1 halves the median E where a + b <= 0.01 | held: 6.71 to 1.03 (86 points) |
| 2. C1 never worse than S by more than 3 units | **failed**: 9 points, by up to 339 units, all of the third cause, where C1 moves the noise rather than the bias |
| 3. C2 brings every point within 2 units | **failed**: 36 of 160 above, worst 2575, the third cause |
| 4. Point of #518: C1 within 3E-12, C2 within 1E-12 | held: 1.64E-12 and 4.4E-13 |
| 5. C1 makes no more `Log` or `Exp` calls than S | held: 3.76 against 6.77 `Log` per forward evaluation, the same `Exp` |

## Cost (operation counts in the model; not times)

| | `Log` per forward evaluation | `Exp` | Fraction terms | Forward evaluations per call |
| --- | ---: | ---: | ---: | ---: |
| S | 6.77 | 1.81 | 6.2 | 21.4 |
| C1 | 3.76 | 1.81 | 6.2 | 21.2 |
| C3 | 3.76 | 1.81 | 10.0 | 19 (median) |

C1 is cheaper than the source: three `Log` fewer per evaluation, the same
series. C3 adds fraction terms where it evaluates beyond the mean. C2 adds up
to three pair fractions on ill-conditioned points only; #359 measured the pair
fraction at 6 to 580 times the binary64 one. About 20 forward evaluations per
call come from the seed (at the point of #518 it starts at U = 0.78, the
leading-term inversion) and the bisection it needs; a better seed for shapes
below one would cut the cost more than any of the changes above.

## What the evidence supports

1. The defect of #518 is in the forward function, not in the inverse's loop:
   a bias of about 8 units of p from `PROB_LogBeta` at small shapes, plus the
   fraction's noise. C1 removes the bias at a lower cost.
2. The holdout found a larger defect than the one reported: a small tail
   taken as a complement, worth up to 13437 units of p and 1.5E-11 relative
   at points not in any committed grid. C3 removes most of it (worst 5.7E-12); what remains, up to 20 units,
   is the binary64 fraction evaluated beyond its mean.
3. Reaching the best Double (E < 1) everywhere needs the pair fraction on the
   ill-conditioned points (C2 on C3); its cost in Excel is not known.

C3 and the combination C2 + C3 were not planned; they need a fresh holdout
before any claim.

## To do in Excel

Not run; nothing above is an Excel measurement except the development rows
marked as such:

1. ~~Export the holdout~~: done on 2026-12-04, see *Measured in Excel*.
2. ~~After a change in VBA~~: the registered rule (C3) was judged on
   2026-12-04 and rejected; see `../beta_inverse_small_shape_fix/RESULT.md`.
3. The cost per call in Excel of S, C1, C3 and the pair polish, with the
   exporter of `benchmark/pair_route_cost/`.

## Measured in Excel, 2026-12-04

Excel run 47311634223 on `6424b58` (Excel 16.0 build 20723, 64-bit) exported
the 160 holdout points (study export `xbi_tiny`), the library and `BETA.INV` at
the same binary64 arguments, passed through cells:

| | E median | E max | Points with E > 2 | Relative error max |
| --- | ---: | ---: | ---: | ---: |
| Library, measured | 3.39 | 5145 | 98 | 9.9E-11 |
| `BETA.INV`, measured | 1.30 | 27.3 | 65 | 2.7E-11 |

The library is behind `BETA.INV` above the floor of 1E-12 at **44 of the 160
points**, worst h111: 9.9E-11 against 3.3E-12. At 10 of the 44 its E exceeds
100, the size of the third cause. On the same 44 points the Python variant C1
would not be behind Excel (or would be within 1E-12) at 27, and C3 at all 44;
these are the model's figures, not Excel's.

The measurement is the first of the steps listed under *To do in Excel*. The
maintainer moved #518 to v1.0.1 on 2026-12-04: the change is to be registered
and judged on a fresh holdout before any VBA.

    python evaluate_excel.py

## References

- A. R. DiDonato and A. H. Morris, Algorithm 708: Significant digit
  computation of the incomplete beta function ratios, ACM TOMS 18 (1992):
  the small-shape factor (functions gam1, gamln1, algdiv).
- G. W. Cran, K. J. Martin and G. E. Thomas, Remark AS R19 and Algorithm
  AS 109, Applied Statistics 26 (1977): the seed of the source for shapes
  above one.
- N. M. Temme, Asymptotic inversion of the incomplete beta function, J.
  Comput. Appl. Math. 41 (1992), and A. Gil, J. Segura and N. M. Temme,
  Efficient algorithms for the inversion of the cumulative central beta
  distribution, Numer. Algorithms 74 (2017): starting values for small shapes.
- N. J. Higham, Accuracy and Stability of Numerical Algorithms, 2nd ed.,
  SIAM (2002): backward error and conditioning, the measure E above.

The references are cited from memory: author, title and year are given as
known; pages and editions were not checked in this study.
