# #518, third attempt: the one-step polish — result, 2026-12-05

**The rule is accepted.** Judged against `PREREGISTRATION.md` (`6cc91b7`),
written before any VBA of the rule, on the candidate's export before it was
applied (`judge.py`). The export is applied in the commit that holds this text.

## The run

Excel run 47535032417, candidate `782488e` (R1, R2 and R3'; layout in
`9d53ae2`), every grid and study export of the release wave plus `xbi_tiny`,
`xbi_fix`, `xbi_pol`, `xbi_one` and `xbc_cost`. Before: run 47532871270 on the
registration commit (`before.json`).

## Rules

| Id | Outcome | Measured |
| --- | --- | --- |
| K1 | held | 0 of 200 fresh-holdout points behind `BETA.INV` above 1E-12 (58 before) |
| K2 | held | every value the Double nearest the reference or a neighbour (2 of 200 before); E median 0.000, max 0.131 (before: 4.23 and 18442) |
| K3 | held | 0 of the 560 development points behind `BETA.INV` above 1E-12 |
| K4 | held | 25 observations changed, 0 problems |
| K5 | held | regression 3088/3088; strict accuracy gate passes with no contract changed (`refresh_evidence.py`) |
| K6 | held | time per call after over before, net of the timing loop: median 7.33 (limit 10), max 19.20 (limit 50) |

## Predictions against the run

The accuracy is the one predicted (`predictions.json`: E max 0.131, no point
above 1). The cost was underestimated: `cost_model.json` gave a median ratio
of 5.0 and a maximum of 8.4, the run measured 7.33 and 19.20. After, the call
takes 525 us net at the median and 1819 at most (73 and 105 before). The
model fitted two terms on one run of a different rule; within its limits, but
not a measurement.

## The Excel floor

The floor point recorded against #518, `holdout:L553` (shapes 0.0002 and
3E-5), is no longer behind Excel; its disposition is removed from
`../excel_function_map/floor_dispositions.json`. The Beta family's worst
error on the floor grid goes from 8.8E-12 to 2.8E-13, with no inferior point
(`CONTRIBUTING.md`, generated).

## Amendment after review, 2026-12-05

Review of the accepted candidate found a regression the holdouts could not
show: their quantiles lie in [0.02, 0.98]. With a quantile near zero and a
lower-tail probability above one half, rule R2 ran the upper tail's fraction
at an argument that is nearly one. Its step count grows like 9 / sqrt(U) and
past 100000 it does not settle, so `K_STATS_Beta_InverseCumulative(0.75,
0.001, 0.1)`, which answered before #518, failed.

**The rule was changed after its registration.** R2 now forces the matched
tail only where U and 1 - U are at least 2^-6 (`PROB_BETAINV_DIRECT_MIN`);
nearer an end the mean chooses, as before #518, and the polish forms the
upper tail as one minus the lower tail in pairs. The bound was chosen from
the model's step counts, not from an Excel run. Candidate `043146d`; the
evidence is of run 47559751839 on `11dd6cb`, the same source with four more
points in the floor grid.

`judge.py`, unchanged, on that run:

| Id | Outcome | Measured |
| --- | --- | --- |
| K1 | held | 0 of 200 |
| K2 | held | E median 0.000, max 0.131, as before the amendment |
| K3 | held | 0 of 560 |
| K4 | **reported as failed** | 8 observations changed, 8 problems: the four rows added to the main grid and their four floor points, which had no observation before and which the judge cannot read as a change. No observation that existed moved |
| K5 | held | regression 3088/3088; strict accuracy gate passes |
| K6 | held | 0.79 at the median and 0.86 at most, against the first candidate's applied cost grid, not against before: the amendment did not add cost |

The judge therefore prints REJECTED on K4. It is left as registered; the
reading above is a judgement made after the fact and is stated as one.

The four new main-grid rows (regime `tiny_unbalanced_representable`) are
within 2.1E-15 relative of their references. At (0.75, 0.001, 0.1), where
one part in 1E15 of p moves the quantile by one part in 1E12, the library
returns 2.07031269503873E-121, the reference to the 15 digits exported, and
`BETA.INV` returns 1.1E-16.
