# #518, second attempt: development, 2026-12-05

The first attempt (`../beta_inverse_small_shape_fix/`, rule C3) was rejected:
9 of the 360 holdout points stayed behind `BETA.INV` above 1E-12, all with E
at most 11.2, the noise of the binary64 residual. This note develops the next
rule in Python before any registration or VBA. **Both holdouts read here were
seen when the first attempt was judged: nothing below is a test.**

    python develop.py              # the summary, development.json
    python develop.py --precision  # precision.txt

## C4

C3 (the small-shape factor and the matched tail computed directly), then a
polish of the solved member U:

1. Newton steps on the residual of the matched tail, evaluated in pair
   precision (mpmath at 32 digits stands in for it), until a step returns U
   (at most 4);
2. the best of U and its two adjacent Doubles by that residual.

## Results

| Holdout | Points modelled | E median | E max | Relative error max | Behind `BETA.INV` above 1E-12 | Pair evaluations per call |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Study (160) | 160 | 0.001 | 0.31 | 1.4E-16 | 0 | 5 |
| First attempt's fresh (200) | 198 | 0.000 | 0.25 | 1.2E-16 | 0 | 5 |

C4 returns the Double nearest the root at every modelled point. The two
unmodelled points settle on the pair loop of #359, which `source_model.py`
does not port; in VBA the polish follows that loop too.

## How accurate the residual must be

The tail perturbed by a random relative error of 2^-k (`precision.txt`, three
seeds), the rest exact:

| k | Behind `BETA.INV` (study, fresh) | E max |
| ---: | --- | ---: |
| 49 | 10-11, 19-22 | about 15 |
| 50 | 2-4, 4-8 | about 7.5 |
| 51 | 0-2, 0-3 | about 3.8 |
| 52 | 0, 0 | about 2.0 |
| 53 | 0, 0 | about 1.0 |
| 56 | 0, 0 | 0.40 |

The binary64 residual makes several roundings (the factor's `Log` and `Exp`,
the three log-gamma terms, the fraction), about 2^-50 together: that is the
first attempt's outcome. A residual at 2^-52 already holds on these points
with no margin; 2^-56 or better leaves E below 0.5. Pair arithmetic (about
2^-100) has the margin.

## What the VBA needs

| Piece | In the library |
| --- | --- |
| Pair fraction | `PROB_TryBetaContinuedFractionPair`, but it rounds its result to a Double: a variant returning the pair is needed |
| Pair `Log` | `PROB_B64_PairLog` |
| Pair add, multiply, divide | `PROB_BP_Add`, `PROB_BP_Mul`, `PROB_BP_Div` |
| Pair `Exp` | none in the pair representation (`PROB_DD_SG_Exp` uses another one) |
| Pair log Gamma(1 + z) for z <= 0.25 | none: the series of `PROB_LogGamma1pSeries` with its coefficients as pairs |

## Cost

Five pair evaluations per call, each a pair fraction and a pair factor, on
top of the about 20 binary64 evaluations of the loop. #359 measured the pair
fraction at 6 to 580 times the binary64 one. The time in Excel is not known;
the region (a + b <= 0.25) is narrow. A gate on the sensitivity (polish only
where one unit of p moves the root by more than 5E-14) would skip about half
of these points (76 of 160, 113 of 200 are above it), at the price of a
parameter that can leave a point behind; it is not part of C4.
