# 15. What changed in v1.0.1

This chapter lists what a user of v1.0.0 needs to know before upgrading. The full list, tooling included, is in the changelog.

## 15.1 Compatibility

- **No change to the public API.** The 112 `K_STATS_` functions have the same names, arguments, argument order and defaults as in v1.0.0. A formula or VBA call that worked in v1.0.0 works unchanged.
- **The same six modules, in a new folder.** The modules and their import order are unchanged (section 4.2). In the repository and in the bundle they are now in `src/modules/`, and the regression harness in `tests/`.
- **Results can change in their last digits.** The corrections of section 15.3 move some results, most by less than 1E-12 relative. Where your own checks compare against stored v1.0.0 outputs, expect such differences and compare with a tolerance.

To upgrade, follow section 4.6: replace all six modules together, compile, and repeat the checks of sections 4.4 and 4.5.

## 15.2 New in the release

- **The demo workbook**, `Probability-Distributions-Demo.xlsm`, is a release asset (chapter 14). Its SHA-256 is in the release notes.
- **This manual** covers the demo workbook (chapter 14), adds explanatory figures to chapters 5, 6 and 7, and records these changes. The v1.0.0 manual is kept unchanged.

## 15.3 Corrections that change results

| Functions | What changed |
|---|---|
| Beta, F, Student t, Binomial and Negative Binomial cumulative and survival, and their inverses | The factor of the incomplete beta is computed more accurately below $a + b = 1000$. Before, it could lose up to 5E-13 relative. The balanced Beta cumulative and survival are now guaranteed to 1E-13 (section 10.3). |
| The same functions, with $a + b$ from 1E5 | The incomplete beta kept its last digits: on 168 points measured in Excel the worst error fell from 2.6E-11 to 1.1E-15. |
| Student t cumulative and survival, below 1E5 degrees of freedom | Up to 3.16E-12 before, at $t$ near 2 to 3; now within 2.9E-14 for 1999 to 1E5 degrees of freedom and an absolute $t$ up to 16, and within 9.9E-16 beyond 16 on the measured points (section 10.4). |
| `K_STATS_Beta_InverseCumulative`, `K_STATS_F_InverseCumulative` at a probability extremely close to 0 | Off by up to 1.1E-8, or not converging, or `#VALUE!`; now within 3E-15 on 417 measured points. |
| `K_STATS_Beta_InverseCumulative` with shapes summing to at most 0.25 (and the F inverse with degrees of freedom summing to at most 0.5) | The quantile is now the nearest Double or a neighbour on the measured points. |
| Poisson, Binomial, Negative Binomial, Geometric and Hypergeometric mass functions; Gamma, Chi-square, Beta, F and Student t densities | Far from the mean or mode they could be less accurate than Excel, by up to 1.7E-12 relative. On the measured points the worst error is now between 4E-16 and 2E-15. |
| The five discrete inverses | A probability that lies exactly on a step of the cumulative function now returns that step: `K_STATS_Binomial_InverseCumulative(0.75, 2, 0.5)` returns 1, not 2 (section 7.5). |
| Normal and Lognormal functions called from VBA with a standard deviation that is not a number | `#NUM!` like every other invalid parameter, not `#VALUE!`. A worksheet cell cannot hold such a value. |

The figures are measurements in Excel on the points named in the changelog. They do not widen or tighten any guarantee except the balanced Beta one.

## 15.4 Speed

- Beta and F inverses are 7 to 528 times faster where the member of the pair they solve for settles below the mean of its distribution, and 2 to 3 times faster elsewhere, where they still take 0.4 to 6 ms per call.
- Beta inverses with shapes summing to at most 0.25 take about 7 times as long as before, about 0.5 ms per call.
- Some densities and mass functions take a slower, more accurate route far from the mode or at very large shapes (section 10.5).

## 15.5 Documentation

- Chapter 10 now states the v1.0.1 guarantees and register. The v1.0.0 manual compared the limitation "Student t just below 1E5 degrees of freedom" with 1E-13; the guarantee of that region is 1.3E-12.
- Chapter 2 names the Excel build of the current regression record; chapter 3 lists the manual and the demo workbook among the release assets.
