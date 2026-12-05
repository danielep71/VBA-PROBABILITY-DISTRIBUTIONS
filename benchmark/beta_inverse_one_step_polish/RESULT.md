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
