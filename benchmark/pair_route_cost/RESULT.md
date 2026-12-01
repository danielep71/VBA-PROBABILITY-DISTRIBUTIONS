# The cost per call of the pair routes — result, 2026-12-01

The pair rules of #498, #501, #496, #504, #365 and #495 were each accepted on
accuracy, and each recorded that its cost is measured before the release.
This is that measure. It decides nothing; it is the figure the threshold of
#495 and the target of the release are to be decided on.

## The method

One exporter (`M_STATS_PROBDIST_PRC.bas`) and one grid of 51 rows, timed in
Excel twice on the same runner:

- **before**: Excel run 46628836424, on `a92f241`, a temporary commit whose
  tree is that of `442c9ec` (the release branch before the six rules) with
  the exporter, the grid and the study export. Kept as
  `pair_route_cost_before.csv`;
- **after**: Excel run 46631175702, on `e3caad9`, the release branch at
  `910da20` with this study. Applied as `82f2756`, and kept as
  `pair_route_cost_pairs.csv`: the live `pair_route_cost_grid.csv` is
  exported again by later waves (the rule of #513).

Both ran Excel 16.0 build 20723, 64-bit, and both passed the regression of
their own source first. The exporter calls public functions only. A call is
repeated, the count doubling, until a round lasts a tenth of a second; three
rounds are timed with the performance counter and the fastest is kept. The
time of the timing loop alone (0.072 µs before,
0.095 µs after) is subtracted from every row.

    python analyze.py --check

## The result

| Rows | Points | Before, µs | After, µs | After / before |
| --- | ---: | ---: | ---: | ---: |
| no pair rule (control) | 8 | 0.8 to 289 | 0.9 to 293 | 1.00 to 1.08 |
| #498: Poisson and Binomial mass, Gamma density | 9 | 4.0 to 7.2 | 32.1 to 150 | 7.68 to 21.12 |
| #501: Beta, F and Student t densities | 9 | 3.5 to 5.8 | 46.3 to 130 | 12.77 to 31.74 |
| #496: Hypergeometric mass | 3 | 13.1 to 14.8 | 87.6 to 263 | 6.67 to 17.81 |
| #504: Negative Binomial and Geometric mass | 5 | 3.6 to 7.2 | 37.3 to 173 | 10.27 to 25.91 |
| #365: Student t tail beyond 16 | 4 | 5.7 to 6.0 | 293 to 393 | 50.32 to 65.64 |
| #495: incomplete beta from A + B = 1E5 | 12 | 7.3 to 334 | 1,463 to 82,445 | 189.10 to 353.20 |

The eight control rows are on routes no pair rule changed. They agree between
the two runs within 2 percent, but for one within 8 percent
(`Beta_Cumulative(0.5; 49999; 49999)`, just below the threshold of #495). The
ratios below are therefore figures of the source, not of the day.

- **Mass functions and densities** (#498, #501, #496, #504) cost 7 to 32
  times as much. They take the pair route at every argument, the smallest
  included: `Binomial_PMF(4; 10; 0.3)` goes from 7 µs to 150 µs. For most
  of these functions the ratio falls as the arguments grow; the Negative
  Binomial mass is an exception.
- **The Student t tail beyond 16** (#365) costs 50 to 66 times as much:
  about 300 to 400 µs a call. The control `StudentT_Survival(16; 50000)`, on
  the route of pull request 492, which already has the pair fraction, is at
  290 µs in both runs.
- **The incomplete beta from A + B = 1E5** (#495) costs 190 to 350 times as
  much. At the centre the call takes 9 ms at `A + B` = 120000 and 82 ms at
  1E8; away from the centre 1.5 ms to 6.8 ms.

## Every row

| Class | Call | Before, µs | After, µs | After / before |
| --- | --- | ---: | ---: | ---: |
| ctl | `NormalStandard_Cumulative(1.3)` | 0.8 | 0.9 | 1.00 |
| ctl | `Beta_Cumulative(0.3; 2.5; 4)` | 5.3 | 5.5 | 1.02 |
| ctl | `Beta_Cumulative(0.42; 300; 400)` | 10.4 | 10.6 | 1.02 |
| ctl | `Binomial_Cumulative(40; 100; 0.4)` | 9.9 | 9.9 | 1.01 |
| ctl | `StudentT_Survival(2; 30)` | 9.4 | 9.4 | 1.01 |
| ctl | `StudentT_Survival(16; 1000)` | 6.1 | 6.1 | 1.00 |
| ctl | `StudentT_Survival(16; 50000)` | 289 | 293 | 1.01 |
| ctl | `Beta_Cumulative(0.5; 49999; 49999)` | 36.2 | 39.0 | 1.08 |
| #498 | `Poisson_PMF(3; 2.5)` | 4.6 | 69.8 | 15.03 |
| #498 | `Poisson_PMF(120; 100)` | 4.7 | 68.0 | 14.51 |
| #498 | `Poisson_PMF(1002000; 1000000)` | 4.2 | 32.1 | 7.68 |
| #498 | `Binomial_PMF(4; 10; 0.3)` | 7.1 | 150 | 21.12 |
| #498 | `Binomial_PMF(60; 200; 0.25)` | 7.2 | 124 | 17.23 |
| #498 | `Binomial_PMF(4990000; 10000000; 0.5)` | 6.5 | 66.7 | 10.21 |
| #498 | `Gamma_Density(2.5; 3; 1)` | 4.2 | 69.9 | 16.77 |
| #498 | `Gamma_Density(90; 100; 1)` | 4.2 | 59.6 | 14.32 |
| #498 | `Gamma_Density(1020000; 1000000; 1)` | 4.0 | 46.2 | 11.66 |
| #501 | `Beta_Density(0.3; 2.5; 4)` | 4.3 | 130 | 30.13 |
| #501 | `Beta_Density(0.42; 300; 400)` | 4.3 | 79.8 | 18.48 |
| #501 | `Beta_Density(0.5003; 1000000; 1000000)` | 4.0 | 55.2 | 13.77 |
| #501 | `F_Density(1.2; 5; 9)` | 5.8 | 118 | 20.23 |
| #501 | `F_Density(0.9; 300; 900)` | 5.6 | 102 | 18.13 |
| #501 | `F_Density(1.001; 1000000; 2000000)` | 4.9 | 63.2 | 12.77 |
| #501 | `StudentT_Density(1.5; 7)` | 4.0 | 128 | 31.74 |
| #501 | `StudentT_Density(5; 1000)` | 3.5 | 66.3 | 18.91 |
| #501 | `StudentT_Density(20; 1000000)` | 3.5 | 46.3 | 13.09 |
| #496 | `Hypergeometric_PMF(3; 10; 20; 50)` | 14.8 | 263 | 17.81 |
| #496 | `Hypergeometric_PMF(120; 500; 2000; 9000)` | 14.1 | 195 | 13.85 |
| #496 | `Hypergeometric_PMF(40000; 100000; 400000; 1000000)` | 13.1 | 87.6 | 6.67 |
| #504 | `NegativeBinomial_PMF(4; 3; 0.4)` | 7.2 | 165 | 23.02 |
| #504 | `NegativeBinomial_PMF(300; 200; 0.4)` | 6.5 | 105 | 16.06 |
| #504 | `NegativeBinomial_PMF(21622; 150000; 0.9)` | 6.7 | 173 | 25.91 |
| #504 | `Geometric_PMF(3; 0.2)` | 3.7 | 72.9 | 19.69 |
| #504 | `Geometric_PMF(5000; 0.002)` | 3.6 | 37.3 | 10.27 |
| #365 | `StudentT_Survival(20; 30)` | 5.7 | 323 | 56.41 |
| #365 | `StudentT_Survival(20; 1000)` | 6.0 | 393 | 65.64 |
| #365 | `StudentT_Survival(24; 50000)` | 5.9 | 381 | 64.61 |
| #365 | `StudentT_Survival(40; 1999)` | 5.8 | 293 | 50.32 |
| #495 | `Beta_Cumulative(0.5; 60000; 60000)` | 38.7 | 9,215 | 238.25 |
| #495 | `Beta_Cumulative(0.5; 1000000; 1000000)` | 93.1 | 23,493 | 252.32 |
| #495 | `Beta_Cumulative(0.5021; 1000000; 1000000)` | 7.3 | 1,501 | 204.84 |
| #495 | `Beta_Cumulative(0.5; 50000000; 50000000)` | 330 | 82,445 | 250.05 |
| #495 | `Beta_Survival(0.5003; 50000000; 50000000)` | 7.7 | 1,463 | 189.10 |
| #495 | `Binomial_Cumulative(125000; 250000; 0.5)` | 51.1 | 11,564 | 226.49 |
| #495 | `Binomial_Cumulative(5000000; 10000000; 0.5)` | 159 | 38,924 | 245.18 |
| #495 | `Binomial_Survival(5004800; 10000000; 0.5)` | 12.7 | 3,925 | 307.97 |
| #495 | `NegativeBinomial_Cumulative(554000; 5000000; 0.9)` | 19.3 | 6,833 | 353.20 |
| #495 | `F_Cumulative(1; 200000; 300000)` | 46.8 | 10,801 | 231.04 |
| #495 | `F_Cumulative(1; 100000000; 100000000)` | 334 | 82,281 | 246.01 |
| #495 | `F_Survival(1.0008; 100000000; 100000000)` | 9.6 | 2,569 | 268.39 |

## What this does not say

- One runner, one Excel build, one export of each source. The fastest of
  three rounds removes most of what is not the function; the control rows
  bound the rest.
- A call from a worksheet cell adds the cost of the cell, which is not
  measured here.
- Where the time of the pair route goes (the pair arithmetic, its logarithm,
  the calls) is not measured: this study times public functions whole.
- Nothing is said about accuracy: the accuracy of each rule is in its own
  study.
