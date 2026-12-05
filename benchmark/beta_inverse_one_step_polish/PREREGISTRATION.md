# #518, third attempt: the one-step polish — registration, 2026-12-05

Written before any VBA of the rule, and **knowing the outcome of the second
attempt** (`../beta_inverse_pair_polish/RESULT.md`): its rule reached the
accuracy (K1 to K4 held) and was rejected on cost (median 24.5 times before,
limit 10). The rule below was chosen on a cost model fitted to that run
(`cost_model.py`, `README.md`) and on the 560 points of the three holdouts
seen so far; it is judged on a new one. No file under `src/` changes in the
commit that holds this text.

## The rule

For the shapes Sa, Sb of the member `PROB_TryBetaInvRegularized` solves for,
where **Sa + Sb <= 0.25** (`PROB_LG1P_SERIES_MAX`), outside the routine before
#35. Elsewhere nothing changes.

**R1 and R2**, as registered in the first attempt: the factor without the
`PROB_LogBeta` cancellation, and the matched tail computed directly.

**R3', the one-step polish.** After the loop that settles U (the binary64 loop
or the pair loop of #359):

1. The residual of the matched tail at U is evaluated in pair arithmetic as in
   the second attempt (pair `Exp`, log-gamma ratio, the target subtracted as
   a pair), except that the pair continued fraction stops when its increment
   is within **2^-64** of one (2^-100 in the second attempt).
2. A Newton step V = U - r / f, f the density in binary64, rounded to a
   Double. If V is not in (0, 1) the polish ends and keeps U. Otherwise U
   becomes V, and the polish ends if the step was at most **65536** times the
   spacing of the Doubles above the old U; else it takes another step, at
   most 4 in all.
3. No comparison with the adjacent Doubles and no evaluation after the last
   step.
4. If a pair piece declines, U from the loop is kept: the polish never makes
   the call fail.

## What calls the changed procedures

As before: `K_STATS_Beta_InverseCumulative` (a + b <= 0.25),
`K_STATS_F_InverseCumulative` (d1 + d2 <= 0.5, no Excel counterpart), never the
Student t inverse.

## The fresh holdout

`build.py`, seed 51803: 200 points drawn as the earlier attempts' (a and b
log-uniform in [1E-5, 0.125], q0 uniform in [0.02, 0.98], p = I_q0(a, b)
rounded to a Double, references at 100 digits). Grid
`../excel_function_map/beta_inverse_one_step_polish_grid.csv`, study export
`xbi_one`, exact arguments through cells.

The cost grid is the second attempt's, `../pair_route_cost/beta_inverse_cost_grid.csv`
(study export `xbc_cost`, 20 points of its holdout and the timing loop). It is
exported again on the source of before in the commit that follows this one,
with the new grid, so that before is measured on the same runner shortly
before the candidate.

## Acceptance rules

Judged on the candidate's export by `judge.py`, before it is applied.

| Id | Rule |
| --- | --- |
| K1 | Fresh holdout: all 200 points answered on both sides; none where the library is behind `BETA.INV` above 1E-12 |
| K2 | Fresh holdout: at every point the library's value is the Double nearest the reference or one of its two neighbours |
| K3 | The 560 development points (study holdout, first and second attempts' holdouts): all answered; none behind `BETA.INV` above 1E-12 |
| K4 | Every other exported grid: a changed observation is a Beta or F inverse row in the region, within 1E-12 of its reference or nearer than before; no newly inferior floor point |
| K5 | The full Excel regression passes, and the strict accuracy gate with no contract changed |
| K6 | Cost grid: the median over its 20 points of the time per call after over before, each net of the timing loop, at most 10; the largest at most 50 (limits of the second attempt, unchanged) |

## Predictions

From `predict.py` (`predictions.json`), the model in Python on the fresh
holdout; one point (g179) settles on the pair loop and is not modelled.

| | E median | E max | Points with E > 1 | Relative error max |
| --- | ---: | ---: | ---: | ---: |
| S, the source | 5.33 | 18596 | 154 | 8.9E-11 |
| R, the rule | 0.00 | 0.13 | 0 | 1.7E-16 |

The rule evaluates the pair residual once at 196 of the 199 modelled points
and twice at 3; the pair fraction takes 11 steps at the median, 114 at most.

Cost, from `cost_model.json` (fit on run 47530723432, calibration 0.99): the
median ratio after over before 5.0, the largest 8.4. The fit's worst misfit
was 4.9% on 20 points; the estimate is a model, and K6 is judged on the run.
