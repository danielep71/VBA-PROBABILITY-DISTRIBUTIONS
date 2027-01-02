# #626: the choice made from the first wave — amendment 1, 2027-01-02

Written after the first Excel wave (run 53291500005, source `8c34fb4`) and
before any VBA of the library. The public holdout was exported in that wave
and frozen without being read.

## What the registered procedure chose

`bf_study.py --select`, on 579 points and 193 times measured in Excel: the
recurrence, `L*` = 150, `N*` = 300.

| | Above 1E-13 | Worst error | Largest backward step | `P + Q` off one by |
| --- | ---: | ---: | ---: | ---: |
| today | 40 | 5.5E-13 | 6.3E-14 | 3.9E-14 |
| new fraction only | 30 | 4.4E-13 | 6.3E-14 | 1.0E-15 |
| careful factor only | 13 | 5.6E-13 | 2.1E-14 | 4.0E-14 |
| both | 4 | 1.5E-13 | 1.4E-14 | 8.3E-16 |
| both, factor as a pair | 0 | 1.4E-14 | 2.8E-15 | 1.0E-15 |

The new fraction with the careful factor takes 1.09 times the time of today
at the median ordinary row, and up to 2.1 times, or 3 microseconds more, at
the smallest shapes. With the factor as a pair it takes 74 to 144
microseconds.

## What is used instead, and why

**`L*` = 100 and `N*` = 100.** Both are stricter than the choice: the
careful factor and the route of today are used on less ground.

The procedure takes the largest threshold that no calibration point
contradicts, and the calibration holds only 80 points from 100 to 150. A
denser sample in the model, 68,077 random arguments, contradicts it. The
model agrees with Excel on the first wave to a few units in the last place.

| `abs(L)` | Points | Worst with the careful factor | Above 5E-14 |
| --- | ---: | ---: | ---: |
| below 20 | 22,127 | 1.6E-14 | 0 |
| 20 to 40 | 6,164 | 2.7E-14 | 0 |
| 40 to 60 | 5,882 | 3.7E-14 | 0 |
| 60 to 80 | 5,885 | 5.6E-14 | 2 |
| 80 to 100 | 5,834 | 6.9E-14 | 9 |
| 100 to 120 | 5,607 | 7.6E-14 | 16 |
| 120 to 150 | 8,299 | 1.0E-13 | 70 |
| 150 to 180 | 8,278 | 1.2E-13 | 180 |

At 150 nothing is left of the guarantee. At 100 the worst is 6.9E-14 and a
third of the guarantee is left. At 60 two thirds would be left, for a pair
at every probability below about 1E-26 instead of 1E-43; the longer stretch
in one Double was preferred. The registered limit of 5E-14 is therefore
passed by 11 points of 45,892 below 100, and this text says so rather than
quote the 5E-14.

For the route of today the same sample gives 5.0E-14 for balanced shapes and
7.0E-14 for the others with `A + B` from 200 to 300, and 2.7E-14 and 4.8E-14
below 100.

## One addition: arguments below 1E-100

`PROB_TryBetaCorePair` declines when a mean `N X` is below 1E-100, and the
prototype then kept the careful factor. With a shape between 1/2 and 3 the
far tail lies there. On 38,000 arguments of that corner the model gives up to
1.4E-13 with the prototype and 1.9E-13 with the route of today, both above
the guarantee.

The pair factor therefore multiplies such an argument by `2^192`, exactly,
until its mean is in range, and subtracts `Shape * Bits * Log(2)` from the
logarithm in pairs. In the model the corner is then within 2.4E-15. This
replaces the rule "where the careful factor declines (a mean below 1E-290)
the route of today answers".

The prototypes were not measured with it. 24 points of class `tin`, seed
6263, are added to the variant grid and judged by B1 on the second wave.
They do not enter `--select`, which reads the first wave as frozen in
`bf_before.json`.

One more difference from the prototype `pair`: the factor is taken from the
logarithm of `PROB_TryBetaCorePair` itself, not from the density times
`X Y`, which added two logarithms and took them away again.

## Rules and predictions

B1 to B6 stand as registered. Predictions 1 and 3 change:

- `L*` is 100 by this amendment and not by the procedure, which chose 150;
- the worst Beta error of the second wave is below 7E-14;
- the class `tin` is within 5E-15.
