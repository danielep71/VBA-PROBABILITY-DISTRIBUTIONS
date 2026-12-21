# The pair routes taken only where they are needed (#513)

**Status (2026-12-01): accepted.** Excel run 46702659424 on the candidate
`ff0a50c`: G1 to G5 hold (`RESULT.md`).

The mass functions and densities of #498, #501, #496 and #504 take the pair
route at every argument and cost 7 to 32 times the route in one Double. The
rule takes the route in one Double first and keeps the pair route where the
logarithm of the result or the shape is large enough for it to be needed.

| File | Role |
| --- | --- |
| `RESULT.md` | the verdict, each rule and prediction, the cost, the departures |
| `PREREGISTRATION.md` | the map, the rule and its thresholds, the callers, the rows, rules G1 to G5, predictions |
| `gate_model.py` | the rule in plain binary64, on the models of the four earlier studies |
| `gate_study.py` | builds the holdout grid, keeps the verdicts and the times of the source of before, judges the export |
| `test_gate.py` | the gates in the model, each rule on made-up verdicts |
| `../excel_function_map/pair_gate_holdout_grid.csv` | 196 points, the library and Excel side by side; study export `xpg_gate` |
