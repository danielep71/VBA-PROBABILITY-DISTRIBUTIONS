# The Beta inverse at small shapes: the pair polish (#518, second attempt)

**Status (2026-12-05): rejected on cost** (`RESULT.md`). K1 to K4 held; K6
failed (median 24.5 times the time of before, limit 10). The VBA was reverted.

| File | Role |
| --- | --- |
| `DEVELOPMENT.md`, `develop.py`, `development.json`, `precision.txt` | the rule C4 shaped on the first attempt's two holdouts, and how accurate its residual must be |
| `PREREGISTRATION.md` | the rule (R1, R2, R3 for Sa + Sb <= 0.25), the fresh holdout, rules K1 to K6, predictions |
| `build.py` | writes `holdout.csv` (200 points, seed 51802), `../excel_function_map/beta_inverse_pair_polish_grid.csv` (study export `xbi_pol`) and `../pair_route_cost/beta_inverse_cost_grid.csv` (study export `xbc_cost`); `--check` |
| `predict.py` | the model's predictions on the fresh holdout (`predictions.json`); `--check` |
| `judge.py` | judges the candidate's export against K1 to K4 and K6, before it is applied |
| `before.py`, `before.json` | the source of before on the fresh holdout and the cost grid (Excel run 47527312038); `--check` |
| `pair_model.py` | the pair residual of the rejected VBA, Double by Double |
| `RESULT.md`, `rejected_candidate_47530723432/` | the outcome, and the candidate's holdout and cost observations |

The first attempt is `../beta_inverse_small_shape_fix/`; the study that found
the causes, `../beta_inverse_tiny_shape_study/`.
