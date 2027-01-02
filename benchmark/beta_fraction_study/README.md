# The incomplete beta below A + B = 1E5: fraction, factor and adaptive precision (#626)

**Status (2027-01-02): registered, not measured.** No file under `src/`
has changed. `PREREGISTRATION.md` holds the method; the first Excel wave
fills the grids and fixes the thresholds.

The balanced Beta contracts publish 1E-13 relative. Below the pair route of
#495 the incomplete beta passes it in two places, for two reasons: next to
the change of orientation its continued fraction starts from a difference
that cancels, and in the tails its common factor is the exponential of a
large logarithm formed in one Double.

| File | Role |
| --- | --- |
| `PREREGISTRATION.md` | the derivation, the candidates, the procedure that chooses the thresholds, rules B1 to B6, predictions |
| `bf_model.py` | the candidates in plain binary64, statement by statement as in the VBA prototype |
| `bf_grids.py` | writes the four grids; `--check` compares their keys |
| `bf_study.py` | the model on the grid, the registered choice, the values of before, the judge |
| `regression_cases.json` | 30 additional points below `A + B` = 1E4, with independent references |
| `M_STATS_PROBDIST_BFV.bas` | the prototypes in VBA, outside the library: value and time of each candidate |
| `beta_fraction_variant_grid.csv` | the library and six candidates at the same bits; study export `bfv_variant` |
| `beta_fraction_kernel_cost_grid.csv` | the time per call of each candidate; study export `bfv_cost` |
| `../excel_function_map/beta_fraction_holdout_grid.csv` | public functions against Excel's own; study export `xbf_holdout` |
| `../pair_route_cost/beta_fraction_cost_grid.csv` | the time per call of the public functions and inverses; study export `xbf_cost` |
| `test_bf.py` | the model, the grids, the choice and each rule on made-up figures |
