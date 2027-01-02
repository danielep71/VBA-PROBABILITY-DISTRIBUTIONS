# Index of the numerical studies

Generated from [`studies.json`](studies.json) by `tools/check_studies.py --write`; do not edit. The static checks fail when a study folder is missing here (#294). How a study is run and judged is in the [methodology guide](../docs/methodology/README.md).

The registered rules, the figures and the limits of each study are in its own files. This page only says where to look.

| Study | Issue | Scope | Status | Excel run | Current result |
| --- | --- | --- | --- | --- | --- |
| [`beta_balanced_survival`](beta_balanced_survival/README.md) | #163 | Survival of Beta at balanced shapes | measurement | 42210983927 | [`README.md`](beta_balanced_survival/README.md) |
| [`beta_f_unbalanced`](beta_f_unbalanced/README.md) | - | Beta and F: cumulative, survival and inverse at unbalanced shapes | contracts | not recorded | [`README.md`](beta_f_unbalanced/README.md) |
| [`beta_fraction_study`](beta_fraction_study/README.md) | #626 | Incomplete beta below A + B = 1E5: Beta, F, Student t, Binomial and Negative Binomial tails | accepted with exceptions | 53298949179 | [`RESULT.md`](beta_fraction_study/RESULT.md) |
| [`beta_inverse_one_step_polish`](beta_inverse_one_step_polish/README.md) | #518 | Beta inverse at small shapes, third attempt | adopted | 47559751839 | [`RESULT.md`](beta_inverse_one_step_polish/RESULT.md) |
| [`beta_inverse_pair_polish`](beta_inverse_pair_polish/README.md) | #518 | Beta inverse at small shapes, second attempt | rejected | 47530723432 | [`RESULT.md`](beta_inverse_pair_polish/RESULT.md) |
| [`beta_inverse_small_shape_fix`](beta_inverse_small_shape_fix/README.md) | #518 | Beta inverse at small shapes, first attempt | rejected | 47396998424 | [`RESULT.md`](beta_inverse_small_shape_fix/RESULT.md) |
| [`beta_inverse_tiny_shape_study`](beta_inverse_tiny_shape_study/README.md) | #518 | Beta inverse at small shapes: diagnosis | measurement | 47311634223 | [`RESULT.md`](beta_inverse_tiny_shape_study/RESULT.md) |
| [`beta_inverse_tiny_tail_correction`](beta_inverse_tiny_tail_correction/README.md) | #361 | Beta inverse at very small probabilities: correction | adopted | 48657982649 | [`RESULTS.md`](beta_inverse_tiny_tail_correction/RESULTS.md) |
| [`beta_inverse_tiny_tail_regime`](beta_inverse_tiny_tail_regime/README.md) | #361 | Beta inverse at very small probabilities: measurement | measurement | 48634104755 | [`RESULTS.md`](beta_inverse_tiny_tail_regime/RESULTS.md) |
| [`beta_large_shape_pair_study`](beta_large_shape_pair_study/README.md) | #495 | Incomplete beta from A + B = 1E5: Beta, F and the discrete tails built on it | adopted | 46486516286 | [`RESULT.md`](beta_large_shape_pair_study/RESULT.md) |
| [`beta_prefactor_study`](beta_prefactor_study/README.md) | #175 | Prefactor of the incomplete beta and far Loader deviance | adopted | 45789721558 | [`RESULT_2.md`](beta_prefactor_study/RESULT_2.md) |
| [`cdf_large_shape`](cdf_large_shape/README.md) | - | Incomplete gamma and beta kernels at large shapes | adopted | not recorded | [`README.md`](cdf_large_shape/README.md) |
| [`chisq_reference_study`](chisq_reference_study/README.md) | #22 | Reference values of the Chi-square inverse at large degrees of freedom | references | none | [`README.md`](chisq_reference_study/README.md) |
| [`delta_seam_study`](delta_seam_study/README.md) | - | `PROB_LogGammaDelta` and the two regimes of `PROB_LogBeta` | adopted | not recorded | [`README.md`](delta_seam_study/README.md) |
| [`density_helpers`](density_helpers/README.md) | - | Chi-square and F densities, Normal interval probability, Lognormal parameters from mean and deviation | contracts | renewed | [`README.md`](density_helpers/README.md) |
| [`density_large_shape`](density_large_shape/) | - | Gamma, Chi-square, Beta and F densities at large shapes | adopted | not recorded | [`density_large_shape_grid.csv`](density_large_shape/density_large_shape_grid.csv) |
| [`density_pair_study`](density_pair_study/README.md) | #501 | Beta, F and Student t densities | adopted | 45848441378 | [`RESULT.md`](density_pair_study/RESULT.md) |
| [`deviance_pair_study`](deviance_pair_study/README.md) | #498 | Loader deviance: densities and mass functions far from the mean | adopted | 45822509492 | [`RESULT.md`](deviance_pair_study/RESULT.md) |
| [`envelope_probe`](envelope_probe/README.md) | #3 | Student t, Chi-square and F: limits on the degrees of freedom, forward functions | adopted | not recorded | [`README.md`](envelope_probe/README.md) |
| [`error_behavior`](error_behavior/README.md) | #331 | Every public function: what it returns on bad input | maintained | 43967812085 | [`README.md`](error_behavior/README.md) |
| [`excel_comparison`](excel_comparison/README.md) | - | Excel, the library and SciPy on 29 cases | superseded | not recorded | [`README.md`](excel_comparison/README.md) |
| [`excel_function_map`](excel_function_map/README.md) | #330, #493 | Excel's distribution functions against the library's: the map and the accuracy floor | maintained | renewed | [`floor_results.json`](excel_function_map/floor_results.json) |
| [`expm1_saturation`](expm1_saturation/README.md) | - | `PROB_Expm1` where the exponential is subnormal | adopted | not recorded | [`README.md`](expm1_saturation/README.md) |
| [`f_envelope`](f_envelope/README.md) | - | F cumulative and survival: where accuracy degraded before the prefactor repair | superseded | not recorded | [`README.md`](f_envelope/README.md) |
| [`f_inverse_large_df_study`](f_inverse_large_df_study/README.md) | #35, #359 | Beta and F inverses at unbalanced shapes: pair reconstruction, then its cost | accepted with exceptions | 43920764675 | [`cost/RESULT.md`](f_inverse_large_df_study/cost/RESULT.md) |
| [`gamma_cache_study`](gamma_cache_study/README.md) | #307 | Cache of the two-Double LogGamma behind the Gamma kernel | adopted | 43021836536 | [`RESULT.md`](gamma_cache_study/RESULT.md) |
| [`gamma_call_profile`](gamma_call_profile/README.md) | #348 | Time of a public Gamma call and of the Gamma inverse solver | measurement | 43938463084 | [`README.md`](gamma_call_profile/README.md) |
| [`gamma_cf_study`](gamma_cf_study/README.md) | #26 | Continued fraction of the incomplete gamma: Gamma, Chi-square and Poisson tails | adopted | 42679149964 | [`MAIN_GRID_PROMOTION.md`](gamma_cf_study/MAIN_GRID_PROMOTION.md) |
| [`gamma_inverse_scale_study`](gamma_inverse_scale_study/README.md) | #14 | Gamma and Chi-square inverses where the unit-scale quantile is below the Double range | adopted | 43592089271 | [`RESULT_2.md`](gamma_inverse_scale_study/RESULT_2.md) |
| [`gamma_lower_q`](gamma_lower_q/README.md) | #24 | Survival of Gamma below the branch seam | adopted | 42702557548 | [`README.md`](gamma_lower_q/README.md) |
| [`gamma_recurrence_study`](gamma_recurrence_study/README.md) | #307 | Gamma kernel: reuse of recurrence terms, for speed | rejected | 43048952341 | [`RESULT.md`](gamma_recurrence_study/RESULT.md) |
| [`gamma_route_study`](gamma_route_study/README.md) | #307, #314 | Gamma kernel: where the fast route in one Double is enough | adopted | 43569839650 | [`HOLDOUT_ROUTE_RESULT.md`](gamma_route_study/HOLDOUT_ROUTE_RESULT.md) |
| [`gamma_series_small_shape`](gamma_series_small_shape/README.md) | #23 | Prefactor of the incomplete-gamma series at small shapes | adopted | 42422488108 | [`COMPLETION_RESULT.md`](gamma_series_small_shape/COMPLETION_RESULT.md) |
| [`harness_timing`](harness_timing/README.md) | #298, #307 | Time of the VBA suite and of the Gamma kernel | measurement | 43017348872 | [`README.md`](harness_timing/README.md) |
| [`holdout`](holdout/README.md) | - | Independent holdout of the accuracy contracts | holdout | renewed | [`holdout_summary.md`](holdout/holdout_summary.md) |
| [`holdout_older`](holdout_older/README.md) | - | Independent holdout of the families that predate the first one | holdout | renewed | [`holdout_older_summary.md`](holdout_older/holdout_older_summary.md) |
| [`hypergeometric_pair_study`](hypergeometric_pair_study/README.md) | #496 | Hypergeometric mass function, and the tails anchored on it | adopted | 45873953950 | [`RESULT.md`](hypergeometric_pair_study/RESULT.md) |
| [`inverse_probe`](inverse_probe/README.md) | - | Student t, Chi-square and F: limits on the degrees of freedom, inverses | adopted | not recorded | [`README.md`](inverse_probe/README.md) |
| [`kernel_profile`](kernel_profile/README.md) | #307 | Procedure of the Gamma kernel profile | measurement | 43017348872 | [`harness_timing/DD_KERNEL_PROFILE.md`](harness_timing/DD_KERNEL_PROFILE.md) |
| [`logbeta_study`](logbeta_study/README.md) | - | `PROB_LogBeta` at unbalanced arguments | adopted | not recorded | [`README.md`](logbeta_study/README.md) |
| [`loggamma1p_study`](loggamma1p_study/README.md) | #12 | `PROB_TryLogGamma1p` | adopted | not recorded | [`README.md`](loggamma1p_study/README.md) |
| [`loggamma_regimes_study`](loggamma_regimes_study/README.md) | #12, #15 | `PROB_LogGamma` by regime | contracts | not recorded | [`README.md`](loggamma_regimes_study/README.md) |
| [`negative_binomial_pair_study`](negative_binomial_pair_study/README.md) | #504 | Negative Binomial and Geometric mass functions | adopted | 45888759918 | [`RESULT.md`](negative_binomial_pair_study/RESULT.md) |
| [`normal_tail_study`](normal_tail_study/README.md) | #72 | Upper tail of the Normal family | adopted | 42231334906 | [`README.md`](normal_tail_study/README.md) |
| [`observation_sets`](observation_sets/README.md) | #499 | Observation sets that the export workflow does not renew | maintained | none | [`INVENTORY.md`](observation_sets/INVENTORY.md) |
| [`pair_gate_study`](pair_gate_study/README.md) | #513 | Densities and mass functions: when the pair route is taken | adopted | 46702659424 | [`RESULT.md`](pair_gate_study/RESULT.md) |
| [`pair_route_cost`](pair_route_cost/README.md) | #365, #495, #496, #498, #501, #504 | Cost per call of the pair routes | measurement | renewed | [`RESULT.md`](pair_route_cost/RESULT.md) |
| [`positive_ratio_subnormal`](positive_ratio_subnormal/README.md) | #13 | Gamma and Chi-square where the scaled argument is subnormal | adopted | 43499940834 | [`AMENDMENT_1_RESULT.md`](positive_ratio_subnormal/AMENDMENT_1_RESULT.md) |
| [`reference_oracle_migration`](reference_oracle_migration/README.md) | - | How the log-gamma references are built | references | none | [`README.md`](reference_oracle_migration/README.md) |
| [`stirling_overflow_probe`](stirling_overflow_probe/README.md) | - | `PROB_StirlingError` at very small arguments | adopted | not recorded | [`README.md`](stirling_overflow_probe/README.md) |
| [`student_t_far_tail_study`](student_t_far_tail_study/README.md) | #365 | Student t tail beyond \|t\| = 16, below 1E5 degrees of freedom | adopted | 46174349334 | [`RESULT.md`](student_t_far_tail_study/RESULT.md) |
| [`student_t_large_df_study`](student_t_large_df_study/README.md) | #34, #213, #365 | Student t tails and inverse at large degrees of freedom | adopted | 45625806466 | [`BELOW1E5_RESULT.md`](student_t_large_df_study/BELOW1E5_RESULT.md) |
| [`survival_boundary`](survival_boundary/) | - | Normal, Lognormal and standard normal survival: relative error along the tail | contracts | 42231334906 | [`survival_boundary_summary.md`](survival_boundary/survival_boundary_summary.md) |
| [`t_density_large_df`](t_density_large_df/README.md) | - | Student t density at large degrees of freedom | contracts | not recorded | [`README.md`](t_density_large_df/README.md) |
| [`tchi_large_df`](tchi_large_df/README.md) | - | Student t and Chi-square at degrees of freedom around and above the current limit | measurement | renewed | [`README.md`](tchi_large_df/README.md) |

## Status

| Status | Meaning |
| --- | --- |
| adopted | Its rule, kernel or limit is in the library. |
| accepted with exceptions | Rejected by its registered rules, then accepted by a maintainer's decision recorded in the result. |
| rejected | Its candidate is not in the library; the record is kept. |
| contracts | It set or confirmed accuracy contracts; it changed no kernel. |
| holdout | Independent points that confirm the contracts. |
| references | It examined how reference values are computed, not the library. |
| measurement | It measured; no candidate was judged. |
| maintained | It is kept current and generates a page or a record. |
| superseded | A later study replaces its result; kept as history. |

## Excel run

The number is the run of the Excel VBA Regression workflow, or of a profile workflow, that the current result rests on. Three words stand in for it:

| Word | Meaning |
| --- | --- |
| renewed | The observations are exported again with later evidence exports; the history of the grid gives the last one. |
| not recorded | Exported in Excel by hand, before run numbers were recorded. |
| none | It needs no Excel run. |
