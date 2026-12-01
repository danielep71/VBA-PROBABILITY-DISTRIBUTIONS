# The cost per call of the pair routes

**Status (2026-12-01): the grid and its exporter are written; nothing is
measured yet.**

Several functions carry their large terms as pairs of Doubles (#498, #501,
#496, #504, #365, #495). This study measures what that costs: the time per
call of the public functions, in Excel, on the source of before those rules
and on the source of now, at the same arguments and with the same exporter.

| File | Role |
| --- | --- |
| `build_grid.py` | writes the grid: 51 points, the timing loop alone, nine control rows on routes no pair rule changed, and the rows each rule serves |
| `pair_route_cost_grid.csv` | the grid; the exporter fills calls, microseconds per call and a note; study export `prc_cost` |
| `M_STATS_PROBDIST_PRC.bas` | the exporter: each call is repeated until a round lasts a tenth of a second, three rounds are timed and the fastest is kept |
| `test_cost.py` | the grid against its generator, and the exporter against the grid and the source |
