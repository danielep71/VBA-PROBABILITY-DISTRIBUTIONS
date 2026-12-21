# Results (#361)

Excel export of wave run 48634104755 on commit 2e7584e, recorded in the
evidence commit that follows it. `analyze.py --json` writes
[results.json](results.json).

| kind | path | rows | pair failures | worst public | rows above 1E-12 |
| --- | --- | ---: | ---: | ---: | ---: |
| beta | legacy | 75 | 7 | 2.64E-16 | 0 |
| beta | new | 35 | 3 | 1.10E-16 | 0 |
| f | legacy | 88 | 7 | 1.13E-8 | 45 |
| f | new | 52 | 3 | 1.97E-15 | 0 |

Worst public error is over the rows that returned a value.

## Predictions

1. Confirmed: the worst legacy f error is 1.13E-8 (floor 5.4E-9), and 45
   rows are above 1E-12 (at least 39 predicted).
2. Confirmed on the rows that returned a value: legacy beta x is within
   2.7E-16.
3. Confirmed on the rows that returned a value: every "new" row is within
   2E-15.
4. No prediction was made. There are 20 failures: 19 with "failed to
   converge in 200 iterations" and 1 worksheet error (b097, beta
   A = 1E12, B = 2, p = 1E-15). All 19 have p = 1E-200 or 1E-300 and
   they occur on both paths: beta A = 100 to 1E15 and f d1 = 200
   to 1E10.

## Decision

**Correct.** The legacy rows have public results above 1E-12 (f) and pair
failures (beta and f), so the decision rule applies. The convergence
failures at p = 1E-200 and 1E-300 also hit "new" rows, so they are not
specific to the legacy regime. The correction needs its own registration,
an untouched holdout and an Excel wave, and rows already accepted must come
back unchanged.
