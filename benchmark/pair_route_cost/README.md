# The cost per call of the pair routes

**Status (2026-12-01): measured.** The pair routes cost 7 to 32 times the
route of before for the mass functions and densities, 50 to 66 times for
the Student t tail beyond 16, and 190 to 350 times for the incomplete beta
from `A + B` = 1E5 (`RESULT.md`). No rule is changed here.

Several functions carry their large terms as pairs of Doubles (#498, #501,
#496, #504, #365, #495). This study measures what that costs: the time per
call of the public functions, in Excel, on the source of before those rules
and on the source of now, at the same arguments and with the same exporter.

| File | Role |
| --- | --- |
| `build_grid.py` | writes the grid: 51 points, the timing loop alone, eight control rows on routes no pair rule changed, and the rows each rule serves |
| `pair_route_cost_grid.csv` | the grid; the exporter fills calls, microseconds per call and a note; study export `prc_cost` |
| `M_STATS_PROBDIST_PRC.bas` | the exporter: each call is repeated until a round lasts a tenth of a second, three rounds are timed and the fastest is kept |
| `pair_route_cost_before.csv` | the grid as measured on the source of before the pair rules |
| `pair_route_cost_pairs.csv` | the grid as measured on the source with the pair routes at every argument (evidence `82f2756`); the live grid is exported again by later waves |
| `analyze.py` | subtracts the timing loop and compares the two exports; writes `cost_result.json` |
| `RESULT.md` | the method, the result by rule and every row |
| `test_cost.py` | the grid against its generator, the exporter against the grid and the source, the analysis on made-up times |
