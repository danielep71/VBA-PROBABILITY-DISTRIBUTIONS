# The incomplete beta below A + B = 1E5: fraction, factor and adaptive precision (#626)

**Status (2027-01-02): REJECTED by the registered rules, then ACCEPTED WITH
DOCUMENTED EXCEPTIONS.** The library is corrected; two findings, of B5 and
B6, are named exceptions. `RESULT.md` holds the figures. `PREREGISTRATION.md` holds the method,
`AMENDMENT_1.md` the choice and where it departs from the procedure.

The balanced Beta contracts publish 1E-13 relative. Below the pair route of
#495 the incomplete beta passes it in two places, for two reasons: next to
the change of orientation its continued fraction starts from a difference
that cancels, and in the tails its common factor is the exponential of a
large logarithm formed in one Double.

| File | Role |
| --- | --- |
| `PREREGISTRATION.md` | the derivation, the candidates, the procedure that chooses the thresholds, rules B1 to B6, predictions |
| `AMENDMENT_1.md` | the first wave, the thresholds used and why they are stricter than the procedure's, the arguments below 1E-100 |
| `RESULT.md` | the second wave, the rules, the two exceptions, accuracy, order, time |
| `decision.json` | the exact text of each excepted finding, and the values out of order before; read by `bf_study.py --check` |
| `bf_before.json` | the library and the candidates as first measured, the holdout, ten other grids and the times |
| `bf_model.py` | the candidates in plain binary64, statement by statement as in the VBA prototype |
| `bf_grids.py` | writes the four grids; `--check` compares their keys |
| `bf_study.py` | the model on the grid, the registered choice, the values of before, the judge |
| `regression_cases.json` | 30 additional points below `A + B` = 1E4, with independent references |
| `M_STATS_PROBDIST_BFV.bas` | the prototypes in VBA, outside the library: value and time of each candidate |
| `beta_fraction_variant_grid.csv` | the library and six candidates at the same bits; study export `bfv_variant` |
| `beta_fraction_kernel_cost_grid.csv` | the time per call of each candidate; study export `bfv_cost` |
| `beta_prefactor_cost_grid.csv` | #603: the time per call and the value of the literal factor, the Loader factor and the library; study export `bpc_cost`, read by `../beta_prefactor_study/prefactor_cost.py` |
| `../excel_function_map/beta_fraction_holdout_grid.csv` | public functions against Excel's own; study export `xbf_holdout` |
| `../pair_route_cost/beta_fraction_cost_grid.csv` | the time per call of the public functions and inverses; study export `xbf_cost` |
| `test_bf.py` | the model, the grids, the choice and each rule on made-up figures |
