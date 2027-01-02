# #626: the incomplete beta below A + B = 1E5 — result, 2027-01-02

Registration `PREREGISTRATION.md` (`8c34fb4`), thresholds `AMENDMENT_1.md`
(`aa3dc2e`). The candidate is `0fbaa1c`. Excel run 53298949179 (Excel 16.0
build 20729, 64-bit) compiled it and passed the regression, 3,180 of 3,180
assertions. The export was judged on the run's artifact before it was
committed as `1de51d4`.

**Result by the registered rules: REJECTED.** Two findings, one of B5 and
one of B6. Rules and thresholds stay as registered.

**Decision of the maintainer, 2027-01-02: ACCEPTED WITH DOCUMENTED
EXCEPTIONS.** The exceptions are those two findings with those figures, and
nothing else. `decision.json` holds the exact text of each.
`bf_study.py --check` still prints REJECTED first; it then fails on any
finding no exception names, and on an exception whose figures changed. A
further loss is judged again.

    python bf_study.py --check

## The two exceptions

| | Rule | Call | Before | After | Limit |
| --- | --- | --- | ---: | ---: | ---: |
| 1 | B5 | `K_STATS_F_Survival(5; 300; 900)`, first holdout of #175 | 9.93E-14 | 1.07E-13 | 1E-13 |
| 2 | B6 | `K_STATS_StudentT_Survival(1.5; 900)` | 6.42 us | 9.88 us | 9.03 us |

1. **Accuracy of one F value.** The F functions form their two beta
   arguments from `Log(X) + Log(d1) - Log(d2)`. Here they should be 0.625
   and 0.375, which are exact; given those, the model of this route is
   6E-17 off. The loss lies in the arguments. The error of the previous
   route partly offset it. The published guarantee is 1.1E-10. Follow-up:
   #637.
2. **Time of one ordinary Student t value.** The careful factor costs a few
   microseconds more, and it weighs most where the continued fraction is
   short, as with a shape of 1/2. Follow-up: #634.

## The rules

| Id | Outcome |
| --- | --- |
| B1 | held: worst 3.8E-14 on the variant grid, 3.1E-15 on the Beta holdout |
| B2 | held: F 9.2E-13 (before 9.5E-13), Student t 1.2E-14 (unchanged), Binomial 9.8E-15 (2.8E-13), Negative binomial 3.2E-15 (2.4E-13) |
| B3 | held: every row a number, none newly inferior to Excel above 3E-14 |
| B4 | held: largest step backwards 7.3E-15 (6.3E-14); `P + Q` within 2.0E-15 of one (3.9E-14) |
| B5 | **one finding**: exception 1. 392 other changed observations hold |
| B6 | **one finding**: exception 2. The other 36 judged rows hold |

B5 compares with the first wave. The main grid gained 50 rows in between, of
which 48 are points of the floor grid: they have no value of before, so B5
cannot judge them. Their worst error is 1.9E-14 and none is inferior to
Excel.

## Accuracy: 579 points of both waves, 24 of the second only

The variant grid of the first wave held 579 points. Amendment 1 added 24,
below the range of the pair logarithm (class `tin`), which were measured
only once, with the corrected library. Only the 579 can be compared.

| | Points | Above 1E-13 | Worst |
| --- | ---: | ---: | ---: |
| First wave, library of before | 579 | 40 | 5.6E-13 |
| Second wave, same points | 579 | **0** | **3.8E-14** |
| Second wave only (`tin`) | 24 | 0 | 1.2E-15 |

On the 30 additional points of `regression_cases.json`, 10 were above
1E-13; none is now, worst 1.9E-14.

The parts, on the same 579 points, prototypes measured in Excel:

| Fraction | Factor | Above 1E-13 | Worst |
| --- | --- | ---: | ---: |
| of before | of before | 40 | 5.6E-13 |
| **new** | of before | 30 | 4.4E-13 |
| of before | **careful** | 13 | 5.6E-13 |
| **new** | **careful** | 4 | 1.5E-13 |
| **new** | **careful; a pair where the logarithm reaches 100 (the library)** | **0** | **3.8E-14** |
| **new** | a pair everywhere | 0 | 1.4E-14 |

Neither part is enough alone.

## Order of adjacent values

Among the 284 pairs of neighbouring Doubles of the runs `adj` and `reg`,
all of them in both waves, the values in the wrong order went from **20 to
6**:

| Runs | Pairs | Before | After | Largest step before | after |
| --- | ---: | ---: | ---: | ---: | ---: |
| `adj` | 264 | 15 | 6 | 2.9E-14 | 7.3E-15 |
| `reg` | 20 | 5 | 0 | 6.3E-14 | none |

The six that stay were there before, and their values are the same Doubles
as before. They belong to the shapes (3.5, 6.25) and (40.5, 30.25): `A + B`
is below 100 and the logarithm of the factor below 100 in size, where the
previous route still answers. No new inversion appeared.

## Time

Microseconds per call of the public functions, first and second wave
(`../pair_route_cost/beta_fraction_cost_grid.csv`):

| Call | Before | After | Change |
| --- | ---: | ---: | ---: |
| `Beta_Cumulative(0.3; 2.5; 4)` | 6.0 | 5.2 | -13.5% |
| `Beta_Cumulative(0.42; 300; 400)` | 10.4 | 10.0 | -3.9% |
| `Beta_Cumulative(0.5; 49999; 49999)` | 34.9 | 31.2 | -10.7% |
| `F_Survival(1.1; 300; 900)` | 9.6 | 10.6 | +10.8% |
| `Binomial_Cumulative(40; 100; 0.4)` | 9.0 | 9.7 | +8.0% |
| `NegativeBinomial_Survival(1500; 1000; 0.4)` | 15.2 | 14.3 | -5.8% |
| `StudentT_Survival(2; 30)` | 9.0 | 9.5 | +4.9% |
| **`StudentT_Survival(1.5; 900)`** | 6.4 | 9.9 | **+53.7%** |
| **`StudentT_Survival(15; 900)`** | 5.5 | 8.7 | **+58.2%** |
| `F_Survival(3; 400; 600)` | 5.7 | 9.0 | +56.1% |
| `Beta_Cumulative(0.1; 1405; 8594)` | 5.3 | 7.2 | +35.6% |
| `Beta_Cumulative(0.02; 60; 90)`, pair | 4.5 | 141 | 32 times |
| `Beta_Survival(0.55; 20000; 30000)`, pair | 4.5 | 166 | 37 times |
| `Binomial_Survival(2000; 4000; 0.3)`, pair | 6.8 | 158 | 23 times |
| `NegativeBinomial_Survival(2600; 1000; 0.4)`, pair | 7.2 | 158 | 22 times |

- The other ordinary rows changed by -10.8% to +9.6%, the twelve inverses
  by -4.3% to +11.1%. A control that does not use this code changed by
  +11.7% between the two runs, on 0.8 us: differences of that size on the
  short calls are not evidence.
- `StudentT_Survival(15; 900)` is a far row, held by the limit of 250 us, so
  no finding. It is recorded here because it is the same cost as exception
  2. So is the F row, whose logarithm stays below 100.
- The pair factor is paid only where the logarithm of the factor reaches
  100, for values below about 1E-43.

## Accuracy against time

| Route for every argument | Worst on the 579 points | Median time, prototypes of the first wave |
| --- | ---: | --- |
| of before | 5.6E-13 | 1 |
| new fraction, careful factor | 1.5E-13 | 1.09 times; up to 2.1 times at small shapes |
| a pair everywhere | 1.4E-14 | 74 to 144 us a call |
| **the library: a pair from a logarithm of 100** | **3.8E-14** | the second row; the third only in the far tails |

Less than half of the guarantee is used, and the ordinary argument does not
pay for the far tail.

## The predictions

| | Prediction | Outcome |
| --- | --- | --- |
| 1 | `L*` is 100, recurrence kept | the recurrence is kept; the procedure chose 150 and the amendment 100 |
| 2 | The new fraction takes less time per step | not measured per step; with the same careful factor the long fractions take 5% to 7% less in all |
| 3 | B1 to B6 hold | **wrong**: two findings. Worst Beta error as predicted, below 7E-14 |
| 4 | The F class changes little | held: 9.5E-13 to 9.2E-13 |
| 5 | Far rows below 200 us | held: at most 166 |
| A1 | Class `tin` within 5E-15 | held: 1.2E-15 |

## What else changed

- **Student t next to |t| = 1.732 (#631).** Three rows joined the main grid;
  by the port of the previous source they were up to 1.1E-11 off, against a
  guarantee of 1.3E-12. Excel measures at most 4.1E-15 now. The previous
  source was not measured at these points.
- **The measured target of `Beta_Survival.balanced`**, 5E-15, is missed by
  the new rows (1.9E-14). It is reported and does not gate; the guarantee of
  1E-13 holds. The contract is unchanged.
- **The references.** The quadrature of `_survival_oracle.py` kept five
  digits near 1E-300 and was corrected; a Binomial sum at 80 digits confirms
  the references of the grid.
- **The ports.** The Student t port is up to 6 units in the last place from
  Excel, at (-1.73190648804; 12000), where the library and its port are 11
  and 17 units from the reference: both form the argument from logarithms,
  whose last digit differs between the two. Its limit in
  `_property_models.py` goes from 4 to 8.

## What stays open

- #637: the arguments of the F functions.
- #634: the cost of the pair routes, and of the Student t calls above.
- #631: closed or not on the evidence above, in its own issue.
