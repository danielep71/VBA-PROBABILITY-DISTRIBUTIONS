# Results (#361 correction)

Candidate R1 to R3 (commit acfdb69), Excel wave 48657982649, evidence commit
b910277, judged against the baseline 31cebd2 by `judge.py`
([results.json](results.json)). **Verdict: accept.**

| grid | kind | path | rows | failures | worst X | worst Y | worst public | above 1E-12 |
| --- | --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| holdout | beta | legacy | 53 | 0 (7) | 1.42E-16 | 3.55E-16 (5.3E-4) | 1.42E-16 | 0 (24) |
| holdout | beta | new | 19 | 0 (1) | 2.07E-16 | 2.66E-16 | 2.07E-16 | 0 |
| holdout | f | legacy | 66 | 0 (14) | 1.09E-16 | 2.45E-16 (6.4E-9) | 2.93E-15 (6.4E-9) | 0 (25) |
| holdout | f | new | 24 | 0 (4) | 5.87E-16 | 1.23E-16 | 2.09E-15 | 0 |
| holdout | diag | new | 5 | 0 (1) | 4.61E-17 | 6.67E-17 | 4.61E-17 | 0 |
| regime | beta | legacy | 75 | 0 (7) | 1.40E-16 | 2.74E-16 (2.6E-3) | 1.40E-16 | 0 |
| regime | beta | new | 35 | 0 (3) | 4.57E-16 | 2.18E-16 | 4.57E-16 | 0 |
| regime | f | legacy | 88 | 0 (7) | 1.78E-16 | 2.49E-16 (1.1E-8) | 2.02E-15 (1.1E-8) | 0 (45) |
| regime | f | new | 52 | 0 (3) | 8.84E-16 | 2.22E-16 | 1.97E-15 | 0 |

Baseline values in brackets where they differ. Worst errors are over the
rows that returned a value.

## Criteria

- H1 PASS: every holdout and regime row returns OK and a value.
- H2 PASS: X, Y and the public result within 1E-12 on every row.
- H3 PASS: every "new" row OK at the baseline returns the same bits.
- H4 PASS: `fip_holdout` and `fip_baseline` unchanged.
- D PASS: the five diag rows, d000 (the overflow) included, return OK.
- H5: the full Excel regression passes (3,088 of 3,088) and every other
  exported grid has 0 changed rows apart from the timing grids
  (`pair_route_cost_grid.csv`, `beta_inverse_cost_grid.csv`). The strict
  accuracy gate runs in the pull request's CI.

## Predictions

1. Held: 21 legacy failures at the baseline, the 21 of the model.
2. Partly: 24 beta and 25 f legacy rows above 1E-12 among those that
   returned (the floor counted 26 and 32 over all rows).
3. Held in Excel too: R1 settles every row the old loop failed.
4. Held: H1 to H5.
