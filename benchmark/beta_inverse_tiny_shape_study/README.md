# The Beta inverse at small shapes (#518)

**Status (2026-12-03): studied in Python; nothing measured in Excel yet.**
`RESULT.md` holds the diagnosis, the variants and what remains to be done in
Excel.

| File | Role |
| --- | --- |
| `PLAN.md` | the point, the diagnosis before the plan, the variants, rules and predictions |
| `RESULT.md` | the result, rule by rule, the exploratory variant, cost, references, the steps left in Excel |
| `source_model.py` | the source path in plain binary64, with the candidate factor (C1) and the direct matched tail (C3) behind flags |
| `reference.py` | roots, densities and sensitivities at 100 digits (mpmath) |
| `build_holdout.py` | writes `holdout.csv` (160 points, seed 518) and `development.csv` (the ten floor-grid points); `--check` |
| `evaluate.py` | evaluates S, C1, C2, C3 and the nearest Double; writes `results.json`; `--check` |
