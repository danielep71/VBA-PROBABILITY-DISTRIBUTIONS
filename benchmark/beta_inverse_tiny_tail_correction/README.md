# Beta inverse: correction of the tiny-tail regime (#361)

Corrects the regime measured in
[../beta_inverse_tiny_tail_regime](../beta_inverse_tiny_tail_regime/RESULTS.md):
convergence failures at very small probabilities and the 1 - U error of the
old routine. The candidate, holdout, criteria and predictions are in
[PREREGISTRATION.md](PREREGISTRATION.md).

| File | Role |
| --- | --- |
| `build_grid.py` | Writes or checks `beta_inverse_tiny_tail_holdout_grid.csv` (167 rows, 120-digit references) |
| `M_STATS_PROBDIST_BTH.bas` | Excel exporter, study export `bth_holdout`; records runtime faults with their number and description |
| `judge.py` | Judges the candidate export against the baseline (criteria H1 to H4 and D) |
| `RESULTS.md`, `results.json` | The verdict on the candidate wave: accept |

```sh
python3 build_grid.py --check
python3 judge.py --baseline                 # after the baseline wave
python3 judge.py --baseline-ref SHA --json  # after the candidate wave
```

The exports run in an Excel wave with `export_studies: btr_regime,bth_holdout,fip_baseline,fip_holdout`.
