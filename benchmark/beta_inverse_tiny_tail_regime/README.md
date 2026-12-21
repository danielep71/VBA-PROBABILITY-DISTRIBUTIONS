# Beta inverse: the tiny-tail regime (#361)

Measures, in Excel, the regime that the pair reconstruction of #35 leaves to
the old routine. In that regime the probability is within 2^-54 of zero and
the quantile is above 1/2. The design, predictions and decision rule are in
[PREREGISTRATION.md](PREREGISTRATION.md).

| File | Role |
| --- | --- |
| `build_grid.py` | Writes or checks `beta_inverse_tiny_tail_grid.csv` (250 rows, 120-digit references) |
| `M_STATS_PROBDIST_BTR.bas` | Excel exporter, study export `btr_regime`: both pair members and the public result |
| `analyze.py` | Judges the export against the references and applies the decision rule |
| `RESULTS.md`, `results.json` | Outcome of the export and the decision |

```sh
python3 build_grid.py --check
python3 analyze.py --floor     # before the export: the best any 1 - U reconstruction can do
python3 analyze.py --json      # after the export
```

The export runs in an Excel wave with `export_studies: btr_regime`.
