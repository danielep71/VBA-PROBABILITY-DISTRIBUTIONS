# The incomplete beta at large shapes as pairs of Doubles (#495)

**Status (2026-11-30): accepted.** The rule passed L1 to L6 in Excel
(`RESULT.md`) and is in `src/`: none of the 168 judged points of the holdout
is inferior to Excel, against 89 before, and the worst error went from
2.6E-11 to 1.1E-15.

From `A + B` = 1E5 the continued fraction of the incomplete beta stagnates
in one Double, and its prefactor is taken at rounded arguments. The rule
takes the two arguments, the logarithm of the prefactor (#501) and the
continued fraction (#35) as pairs of Doubles, for the cumulative and survival
functions of the Beta, F, Binomial and Negative Binomial distributions.

| File | Role |
| --- | --- |
| `PREREGISTRATION.md` | the defect, the diagnosis, the rule, the callers, the references, the rows, rules L1 to L6, predictions; Amendment 1 |
| `RESULT.md` | the wave against L1 to L6 and the predictions; three departures |
| `ls_model.py` | the incomplete beta and the F tails with and without the rule, in plain binary64 |
| `ls_reference.py` | the reference: a Binomial tail summed term by term, and its quantile |
| `ls_study.py` | builds the holdout grid, keeps the verdicts of the source of before, judges the export |
| `test_ls.py` | the reference against two other methods, the model at points of the issue, each rule on made-up verdicts |
| `ls_before.json` | the verdicts of the source of before on the holdout, the points of the issue and eight other grids |
| `../excel_function_map/beta_large_shape_holdout_grid.csv` | 214 points, the library and Excel side by side; study export `xls_shape` |
