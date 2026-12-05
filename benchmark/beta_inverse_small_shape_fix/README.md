# The Beta inverse at small shapes: the registered fix (#518)

**Status (2026-12-04): rejected.** Judged on Excel run 47396998424: K1 and K3
failed; the VBA was reverted. See `RESULT.md`.

| File | Role |
| --- | --- |
| `PREREGISTRATION.md` | the defect, the rule (R1 factor, R2 matched tail, for a + b <= 0.25), the callers, the fresh holdout, rules K1 to K5, predictions |
| `build.py` | writes `holdout.csv` (200 points, seed 51801) and `../excel_function_map/beta_inverse_small_shape_fix_grid.csv` (study export `xbi_fix`); `--check` |
| `predict.py` | the model's predictions on the fresh holdout (`predictions.json`); `--check` |
| `judge.py` | judges the candidate's export against K1 to K4, before it is applied |
| `test_judge.py` | the judge fails K1 to K3 on a holdout with missing rows or observations (evidence suite) |
| `RESULT.md` | the outcome of the rules on the candidate's export |
| `rejected_candidate_47396998424/` | the candidate's observations of the two holdouts, a record; never applied |

The study that found the causes is `../beta_inverse_tiny_shape_study/`; its
`source_model.py` is the model used here.
