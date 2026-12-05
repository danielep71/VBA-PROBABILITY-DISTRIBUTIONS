# The Beta inverse at small shapes: a cheaper polish (#518, third attempt)

**Status (2026-12-05): accepted** (`RESULT.md`). K1 to K6 held; the rule is in
`PROB_TryBetaInvRegularized` (`PROB_BetaInvPolish`).

The second attempt (`../beta_inverse_pair_polish/`) reached the accuracy and
was rejected on cost: median 24.5 times the time of before (limit 10). Here
its cost is modelled before any new VBA.

| File | Role |
| --- | --- |
| `PREREGISTRATION.md` | the rule (R1, R2, R3' for Sa + Sb <= 0.25), the fresh holdout, rules K1 to K6, predictions |
| `build.py` | writes `holdout.csv` (200 points, seed 51803) and `../excel_function_map/beta_inverse_one_step_polish_grid.csv` (study export `xbi_one`); `--check` |
| `predict.py` | the model's predictions on the fresh holdout (`predictions.json`); `--check` |
| `judge.py` | judges the candidate's export against K1 to K4 and K6, before it is applied |
| `before.py`, `before.json` | the source of before on the fresh holdout and the cost grid (Excel run 47532871270); `--check` |
| `RESULT.md` | the outcome |
| `cost_model.py`, `cost_model.json` | the extra time of the rejected candidate fitted on the work its model counts, then variants priced and measured for accuracy |

## The fit

fit: 26.42 us per fraction step, 61.87 us per evaluation; worst relative misfit 0.049; C4 modelled median 24.74 against 24.5 measured: calibration x0.990

The model counts the work of `../beta_inverse_pair_polish/pair_model.py`,
which the candidate's VBA matched on every holdout point (E max 0.486 as
predicted). The calibration is the measured median over the modelled one.

## Variants

Accuracy on the 557 modelled points of the three holdouts seen so far (all
development data now); cost on the 20 points of the cost grid.

| Variant | Stop | E max | E > 0.5 | Behind | Evaluations | Ratio median | Ratio max | Calibrated median | Calibrated max |
| --- | --- | ---: | ---: | ---: | --- | ---: | ---: | ---: | ---: |
| C4 | 2^-100 | 0.486 | 0 | 0 | {3: 3, 4: 554} | 24.7 | 46.5 | 24.5 | 46.1 |
| C4 | 2^-64 | 0.486 | 0 | 0 | {3: 3, 4: 554} | 17.0 | 31.0 | 16.9 | 30.7 |
| C4 | 2^-56 | 0.486 | 0 | 0 | {3: 2, 4: 555} | 14.6 | 27.5 | 14.4 | 27.2 |
| one1 | 2^-64 | 0.486 | 0 | 0 | {1: 4, 2: 553} | 9.0 | 16.0 | 8.9 | 15.8 |
| one1 | 2^-56 | 0.486 | 0 | 0 | {1: 4, 2: 553} | 7.8 | 14.2 | 7.7 | 14.1 |
| one1 | 2^-52 | 3.468 | 56 | 0 | {1: 2, 2: 555} | 7.6 | 13.4 | 7.5 | 13.3 |
| one256 | 2^-64 | 0.486 | 0 | 0 | {1: 292, 2: 265} | 6.3 | 13.5 | 6.3 | 13.4 |
| one256 | 2^-56 | 0.486 | 0 | 0 | {1: 294, 2: 263} | 5.8 | 11.1 | 5.8 | 11.0 |
| one256 | 2^-52 | 3.468 | 56 | 0 | {1: 300, 2: 257} | 5.4 | 10.5 | 5.4 | 10.4 |
| one65536 | 2^-64 | 0.486 | 0 | 0 | {1: 547, 2: 10} | 5.0 | 8.5 | 5.0 | 8.4 |
| one65536 | 2^-56 | 0.486 | 0 | 0 | {1: 547, 2: 10} | 4.4 | 7.6 | 4.4 | 7.6 |
| one65536 | 2^-52 | 3.468 | 56 | 0 | {1: 547, 2: 10} | 4.3 | 7.2 | 4.2 | 7.1 |

`oneL`: Newton steps on the pair residual, each rounded; the loop ends after
a step of at most L Doubles, without evaluating the residual again. C4 is the
rejected rule. The fraction stop of 2^-52 is where the accuracy breaks, as
`../beta_inverse_pair_polish/precision.txt` said.
