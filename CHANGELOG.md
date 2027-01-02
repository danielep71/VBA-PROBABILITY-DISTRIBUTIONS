<div align="center">

# 📜 Changelog

### Release history for tail-aware numerical probability functions

[![Format](https://img.shields.io/badge/Format-Keep_a_Changelog-0969da?style=flat-square)](https://keepachangelog.com/en/1.1.0/)
[![Versioning](https://img.shields.io/badge/Versioning-SemVer-6f42c1?style=flat-square)](https://semver.org/spec/v2.0.0.html)
[![Dates](https://img.shields.io/badge/Dates-YYYY--MM--DD-217346?style=flat-square)](#date-and-version-rules)
[![Staging](https://img.shields.io/badge/Staging-Unreleased_first-d97706?style=flat-square)](#unreleased)
[![Contributing](https://img.shields.io/badge/Changes-Contribution_guide-2ea44f?style=flat-square)](CONTRIBUTING.md)

<br>

**User-visible history · Explicit compatibility · Reproducible evidence · Immutable releases**

</div>

---

All notable changes to **VBA Probability Distributions** are documented here.

This changelog follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/)
and [Semantic Versioning](https://semver.org/spec/v2.0.0.html). It records
released behavior and material unreleased changes; it is not a commit log, issue
tracker, or substitute for release evidence.

Versioning covers public worksheet functions, distribution parameterization, numerical and tail behavior, accuracy claims, convergence and error contracts, diagnostics, and supported Excel environments.

---

## 🧭 Maintenance policy

- Add material changes under **Unreleased** in the same pull request as the
  behavior or documentation they describe.
- Write from the user's perspective: describe the observable result, contract,
  compatibility impact, and migration need.
- Link the owning issue or pull request when it contains useful engineering
  detail.
- Keep entries concise; do not duplicate implementation notes already preserved
  in source, issues, or technical documentation.
- Record only validation actually performed. State skipped environments and
  known limitations plainly.
- Move Unreleased entries into a dated version section during release.
- Do not edit a published release entry except to correct a demonstrable factual
  or link error; annotate material corrections instead of rewriting history.
- Never claim that a tag, binary, workbook, hash, test run, or environment was
  certified unless the evidence binds it to the released source.

See [CONTRIBUTING.md](CONTRIBUTING.md) for change and evidence requirements and
[SECURITY.md](SECURITY.md) for private vulnerability reporting.

<a id="date-and-version-rules"></a>

### Date and version rules

| Rule | Standard |
|---|---|
| Version | `MAJOR.MINOR.PATCH`, without the leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD` |
| Date | Gregorian calendar date in ISO `YYYY-MM-DD` format |
| Ordering | Unreleased first; released versions newest to oldest |
| Comparison | Unreleased → latest tag; each release → preceding tag |
| Patch | Backward-compatible correction or hardening |
| Minor | Backward-compatible capability |
| Major | Incompatible public-contract change |
| Pre-release | State maturity and compatibility boundaries explicitly |

A repository may remain below `1.0.0` while its supported surface is still
forming. Pre-release status does not excuse undocumented breaking changes.

<details>
<summary><strong>Entry categories</strong></summary>

<br>

| Category | Use for |
|---|---|
| **Added** | New supported capabilities, APIs, files, or tests |
| **Changed** | Changes to existing behavior, contracts, tooling, or documentation |
| **Deprecated** | Supported behavior scheduled for removal |
| **Removed** | Removed capabilities or compatibility |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Documentation** | Material documentation-only changes |
| **Validation** | Evidence actually produced |
| **Compatibility** | Upgrade or migration effects |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories needed by a release.

</details>

---

<a id="unreleased"></a>

## [Unreleased]

### Added

- `docs/methodology/README.md`, one guide to how references, accuracy contracts, evidence and studies work, with links to the pages that hold each rule (#294). It states three rules that were applied but not written in one place: when a holdout may be used again, when a prediction is falsified, and who can accept an exception to a registered rule. `benchmark/STUDIES.md` lists every study folder with its issue, scope, status, Excel run and result; it is generated from `benchmark/studies.json`, and the static check `tools/check_studies.py` fails when a folder is missing.

### Changed

- After the publication of v1.0.1 on 2026-12-25 (#591): the project webpage links the v1.0.1 release, its demo workbook and its user manual PDF, states the known layout issue of the demo (#595) and drops the "in preparation" notice (#252); `SECURITY.md` gives the publication date; the acceptance record of the release file, `examples/demo/reference/excel-acceptance-2026-12-25.json` (#262), is linked from the demo README. The changelog section of v1.0.1 keeps the date 2027-01-15 fixed before tagging, since a tagged release is not edited.
- `release/1.0.2` is the active release branch (#605): Dependabot targets it, and the pull request template, `CONTRIBUTING.md`, `SECURITY.md`, `RELEASING.md` and the label guide name it. `release/1.0.1` was deleted after the publication of v1.0.1.
- Stale statements in the Markdown documents corrected after v1.0.1 (#606): the demo workbook and Probability Lab documents, the figure notes, old `src/` source paths, the status notes of the numerical studies and a few technical facts (binary allowlist, `Option Private Module`, Python workflows). Dated records keep their earlier statuses as history. In the acceptance record of the v1.0.1 demo workbook, the manual check that typing over an Explorer formula cell is refused is corrected from `PASS` to `NOT_VERIFIED`, since that sheet is not protected (#600).

### Fixed

- `tools/setup_repository.py` refuses Python below 3.11, the documented and CI-tested minimum; it accepted 3.10 (#220). A test binds every interpreter guard in the repository's Python to that minimum.
- Demo workbook: every sheet is saved protected, without a password, with only the input ranges of the sheet plans unlocked and the formulas visible, and the workbook structure is locked in the file (#600, part 1). `tools/demobuild/Protect-Package.ps1` is the last build step; `M_STATS_PROBDIST_PROTECTION` holds the one protection policy, and `Workbook_Open` restores the user-interface-only mode, which Excel does not save, before the sheets' open handlers write to them. `ci/Test-DemoPackage.ps1` no longer exempts the eight thematic sheets, and `check_delivery.py` reads the saved protection and the unlocked cells from the package.
- The protection of the demo workbook is tested as a user meets it (#600, part 2). `ci/Test-ProtectionUI.ps1`, on the eight thematic sheets: with macros disabled, writing, clearing, deleting and pasting over a formula or a spilled result are refused; with macros enabled, a key typed or Delete pressed on a formula and the Ribbon's Paste over it are refused with Excel's protected-sheet message, through keys posted to the owned Excel window and Windows UI Automation, without global input; the Probabilities grid grows and shrinks under protection with its chart. `ci/Test-HandlerErrors.ps1` injects chart, validation and formatting failures in the Probabilities handler; `Test-ExplorerUI.ps1` checks that every reset leaves its sheet protected; `Test-DemoPackage.ps1` reopens the package with macros enabled.
- Documentation and acceptance of the demo protection (#600, part 3): the demo README, the README sheet and the Explorer guide describe editable inputs, visible protected formulas and the macros that keep their own cells current. `Record-DesktopAcceptance.ps1` asks one protection question per thematic sheet, instead of one for the Explorer, and records the operating system and the artifact.
- Acceptance of the demo protection (#600): `examples/demo/reference/excel-acceptance-2026-12-28.json` records, on the release candidate workbook of `release/1.0.2` (SHA-256 `FECAF560…39E9`), the runner reports including `protection-ui-report.json`, the delivery check and twenty manual checks at desktop Excel, among them one protection result for each of the eight thematic sheets, all PASS. Tested in 64-bit Excel 16.0 only.
- The demo build and test scripts end the Excel process they start (#604). `ci/OwnedExcel.ps1` takes the process id of the owned Excel at start and, at the end, closes the workbook and quits Excel each in its own `try` (a failing close used to skip the quit), releases the references and waits for that process to end; one still running after 5 s is named in the log with its script and stopped by id. A run on the self-hosted runner showed the cause: in 26 of the 30 Excel instances of the job the process was still running after `Quit()`, held by the references the script still had to sheets and ranges; before, it ended only with the PowerShell process, or survived it when a step failed. The 25 scripts of the Distribution Explorer and demo-shell jobs that start Excel use it, and `ci/Run-ExcelVbaTests.ps1` waits for its owned process the same way after its own close and release (its Excel stayed open for ten minutes after a VBA regression run and failed the next Excel job); an Excel the script did not start is never touched, and `ci/Watch-ExcelProcesses.ps1` stays as the job guard.
- Demo workbook: the two-line table headers of the Discrete, Comparison and Risk sheets lost the bottom of their second line, and the Discrete table title ran past its band (#595, known issue of v1.0.1). The table header rows of the Discrete, Comparison, Risk, Diagnostics and Parameters sheets are 36 points high, as the Tails sheet's already were, and the Discrete title reads "Every count around the mean". Values are unchanged.
- `benchmark/check_verification_depth.py` requires the `survival-reference-basis` (#159) and `generator-grid-agreement` (#349) controls, so every one of the 26 controls of `verification_depth.json` is mandatory: removing either now fails the check instead of passing it. `test_verification_depth.py` proves both refusals (#219).
- `tools/check_release_semantics.py` reports a release section above `## [Unreleased]` and a release heading that does not read `## [X.Y.Z] - YYYY-MM-DD`; such a heading was skipped before. A level-2 section that is not a release, such as the maintenance policy, is left alone. The file now differs from its template copy, as `tools/README.md` records (#293).
- `tools/check_doc_commands.py`, run by `run_static_checks.py` as `doc-commands`, fails when a guide cites a Python script that is not tracked or an option the script's argparse parser does not define. It reads the parsers from the source without running anything, and resolves a script from the repository root, from the guide's folder or from a `cd`. Exceptions, each with a reason, are listed in `tools/doc_commands_exclusions.json`. On the current guides it found no wrong command; one README now says where to run `compute_errors.py` from (#293).
- `benchmark/check_public_api.py` compares the public API with the last release tag as well as with `docs/PUBLIC_API.txt`, so a manifest regenerated with `--write` no longer accepts a removed, moved or changed function. Since the release only additions pass: each needs an active contract, an observed main-grid row, an observed holdout row at other arguments, and a record in `docs/public_api_promotions.json`, written by `--write --issue N`. No function was added; the 112 of v1.0.1 are unchanged. The check now needs the release tags of the repository. The procedure is in `docs/PUBLIC_API.md` (#192).
- Evidence debt has one registry, `benchmark/evidence_debt.json`, for main-grid rows without a contract and for survival references below the 25-digit floor (#193). It is empty. `benchmark/check_evidence_debt.py` reads the last release tag, `VERSION` and every committed version of the registry: debt fails when its release is prepared, no release can ship any, an expiry cannot be extended by editing, renaming or re-adding an entry, an entry cannot gain rows, and a function the last release does not hold cannot have debt. The transition mode of `check_grid_coverage.py`, with its `--mode` and `--write-baseline` options, and `survival_reference_debt.json` are removed: `--write-baseline` could register any new gap as v1.0.0 debt and make the gate pass. The procedure is in `benchmark/COVERAGE.md`.
- `benchmark/check_model_properties.py` runs on every pull request and checks range, monotonicity, `P + Q`, inverse round trip and accuracy on tens of thousands of seeded random points, on Python ports of the VBA routes tied to the VBA source and to the Excel observations (#332). It needs no Excel. A failure prints a reproducer that `promote_grid_rows.py` can add to the main grid. Of its first two findings one was the balanced Beta tails, corrected below (#626). The other, in the Normal inverses, is corrected (#629).
- Normal and Lognormal inverses around the median and towards P = 1 (#629). `PROB_NormalInvCDF` refines its starting estimate with the difference between the distribution function and the probability, which was lost in rounding there: `K_STATS_NormalStandard_InverseCumulative` was up to 1.1E-9 relative off for P above 0.99999, and close to P = 0.5 up to 6E-16 absolute, large relative to a quantile close to zero. The guarantee is 1E-12. It now solves for the smaller of P and 1 - P, and around the median measures both terms from 0.5. On 22 new main-grid points Excel measured at worst 1.1E-7 before and 1.9E-16 after. No result changes for P up to 0.3. `K_STATS_NormalStandard_InverseCumulativeFast` is unchanged. Below P = 1E-314, out of reach of a worksheet cell, the guarantee does not hold, as before; `benchmark/numerical_limitations.csv` records it.
- No tracked file holds the path of a user folder (#633). Three evidence logs of November 2026 showed the Windows account of the runner's computer in one line; it now reads `<user>`, and the texts beside them say that the recorded SHA-256 is the original log's. `tools/check_machine_names.py`, a static check, fails on such a path.
- `benchmark/envelope_probe/analyze_envelope_probe.py` reports against the current caps on the degrees of freedom, 1E8 for Student t and Chi-square and 1E10 for F (#221). It still called current the 1E6 and 1E5 of the time of the study. A test fails when its caps differ from the VBA constants.
- Incomplete beta below `A + B` = 1E5 (#626). `K_STATS_Beta_Cumulative` and `K_STATS_Beta_Survival` passed their published 1E-13 guarantee for balanced shapes in two places: next to the change of orientation of their continued fraction, and in the tails. They now use the continued fraction of DiDonato and Morris and a common factor that carries its rounding errors, and a pair of Doubles only where the logarithm of that factor reaches 100. In Excel, on 579 points measured before and after, 40 were above 1E-13 (worst 5.6E-13) and none is now (worst 3.8E-14); adjacent values in the wrong order went from 20 to 6. The Binomial, Negative binomial, F and Student t functions use the same routine; `K_STATS_StudentT_Cumulative` near |t| = 1.732 (#631) is within 4.1E-15 at the three points added. Ordinary calls keep their time within about 11%, except `K_STATS_StudentT_Survival(1.5; 900)`, from 6.4 to 9.9 microseconds; values below about 1E-43 take 140 to 170 microseconds. The rules registered before the change reject it on that call and on one F value, 1.07E-13 against 9.9E-14 (guarantee 1.1E-10); both are accepted as documented exceptions, followed by #634 and #637 (`benchmark/beta_fraction_study/RESULT.md`). No public function, parameter or contract changes.
- `benchmark/README.md` says how each generator computes its survival references (#155). It said that none is formed as `1 - CDF`: several generators do subtract, near or below the mean, where the survival is not small; the smallest case is 0.16, which takes less than one of at least 40 digits. It also said that the audit reads every study grid; nine are outside it and are now listed (#639). A test keeps the table and the audited grids equal. No reference value changes.

## [1.0.1] - 2027-01-15

A usability release. The public API is unchanged: the same 112 functions with the same arguments. It adds the demo workbook as a release asset, a visual guide, a revised user manual and the Probability Lab, and corrects a few numerical results in their last digits, each with its Excel evidence.

### Release contents (#591)

- The release attaches the source bundle, its checksum and build-provenance attestation, the user manual for v1.0.1 as a PDF, and the demo workbook `Probability-Distributions-Demo.xlsm`. The SHA-256 of the manual and of the workbook are in the release notes, not in `SHA256SUMS`.
- Tested environment: Excel 16.0, 64-bit, on Windows, as for v1.0.0. The demo workbook needs desktop Excel 365 or 2024 with macros; 32-bit Office is not tested.
- The distribution review of this release is #592.

### Added

- Distribution Explorer for 16 distributions, built from the hand-formatted
  workbook: dynamic-array outputs (spilled grid of density, survival and
  cumulative, results and charts that follow the plot window), the quantile
  at a probability p, a selectable number of decimals, a family table with
  per-parameter validation, public-API worksheet formulas and mpmath
  reference checks (#254). Every input cell has an input message and an
  error alert in the style of the workbook template; the parameter cells follow the selected
  family (#435). Requires desktop Excel 365 or 2024 with macros.
- The demo workbook becomes a release asset from v1.0.1 (#262): `INSTALLATION.md` promises `Probability-Distributions-Demo.xlsm` with a stable link per version, `RELEASING.md` adds the steps (build from the tag, runner checks, guided desktop pass on that exact file, SHA-256 in the asset table) and the demo README gains a Download section.
- The integrated acceptance record of the demo workbook (`examples/demo/reference/excel-acceptance-2026-12-20.json`, #262): the fourteen automated reports of the self-hosted runner, the delivery check and the thirteen manual checks at desktop Excel, all PASS on the same workbook and SHA-256. Tested in 64-bit Excel 16.0 only.
- The guided desktop pass of the demo workbook (`tools/demobuild/Record-DesktopAcceptance.ps1`, #262) also asks for a single demo tab, a Ribbon click with a second workbook open, the protected and editable cells, the stored Python column of Comparison and a side-by-side look with the template. A check not done is recorded as `SKIPPED` with its reason and the status reads `PASS_WITH_SKIPS`, never `PASS`.
- A last step of the Distribution Explorer `excel` job (`ci/Watch-ExcelProcesses.ps1`, #570) reports every Excel process that started during the job and is still running, with its id, start time and window, and ends one that has no window or shows no workbook. A test run found three: a planted one and two that steps of the job left behind after `Quit`. The job records the Excel processes at its start, and an Excel that was already there, or that shows a workbook, is never ended.
- Desktop acceptance of the demo workbook (#253) in the Distribution Explorer workflow: the native Ribbon's Reset inputs with its confirmation dialog on the seven sheets with inputs besides the Explorer (Cancel changes no sheet, OK changes no other sheet), every button of the navigation bar on every sheet with the current-sheet mark (`ci/Test-DemoBarAndPrint.ps1`), and the printed pages of every sheet exported as PDF with the workbook's own page setup, with a check that the bar does not print.
- The project banner (#251), an editable SVG with a matching PNG (3200 × 800) and a companion note (`docs/visuals/banner.md`): the project name, a subtitle and the standard Normal density with its lower 5% tail shaded. `docs/visuals/generate_banner.py --verify` checks the function and distribution counts against `docs/PUBLIC_API.txt`, recomputes P(Z < −1.6449) with mpmath and checks the contrast of every text colour. It is the image at the top of the README; `assets/social3.jpg` stays the social preview.
- The "From inputs to results" workflow diagram (#249), an editable SVG with a matching PNG and an accessible companion note (`docs/visuals/inputs-to-results.md`): choose the distribution, supply the parameters, select the function and the tail, calculate in a worksheet or in VBA, interpret the result and handle errors, with one worked example (the 0.95 quantile of Gamma(2, scale 1.5), 7.1158). `docs/visuals/generate_inputs_to_results.py --verify` checks every signature, default and failure message drawn against `docs/PUBLIC_API.txt` and the module source, and recomputes the example with mpmath. Linked from the README Quick start. It is an illustration, not an Excel run and not certified accuracy.
- The "Why tail-aware functions matter" figure (#248), an editable SVG with a matching PNG and an accessible companion note (`docs/visuals/tail-aware.md`): the relative error of 1 - F(z) and of direct Survival for the Standard Normal upper tail, z from 0 to 40, against an 80-digit mpmath reference; four worked values; and a Poisson `LogPMF` example. It separates cancellation (z = 10, where the true tail is an ordinary Double) from true underflow (z = 40) and says there is no log-survival function. It is a binary64 illustration, not a VBA or Excel run and not certified accuracy. `docs/visuals/generate_tail_aware.py --verify-reference` recomputes every plotted point.
- The "How parameters change a distribution" figure (#247), an editable SVG with a matching PNG and an accessible companion note (`docs/visuals/parameter-effects.md`): six small multiples (Normal Mean and StdDev, Student t DegreesFreedom, Gamma Shape and ScaleParam, Poisson Mean), one parameter varied at a time over three values, with the fixed parameters stated, scale versus rate explained and a table of the effect of each parameter. It is a binary64 illustration, not a VBA or Excel run and not certified accuracy. `docs/visuals/generate_parameter_effects.py --verify-reference` recomputes all 3672 plotted points against an 80-digit mpmath reference and checks that every density integrates to 1.
- The library against SciPy on the 29 Comparison cases (#536): a README section and a section of `benchmark/excel_comparison/README.md` give the correct digits of both against the same 50-digit mpmath reference, level on 22 cases, library ahead on 5 deep tails, SciPy ahead on 2, with the limits stated (selected cases, one value each). The digits come from one recorded Distribution Explorer run, kept in `benchmark/excel_comparison/scipy_comparison_47860207443.json`; `tests/test_scipy_comparison_claims.py` checks every quoted number against that file.
- Four explanatory diagrams (#533), each an editable SVG with a matching PNG and described in `docs/visuals/wiki-diagrams.md`: how the six source modules fit together, the anatomy of a public call (`K_STATS_Gamma_Density`), the measured target and guarantee of the 180 accuracy contracts, and the path from a merged change to certified Excel evidence. `docs/visuals/generate_wiki_diagrams.py --verify` checks every drawn fact against the repository files (public API, module sources, accuracy guarantees and certification documents). They are illustrations, not Excel runs and not certified accuracy.
- The Distribution Explorer workflow can export every sheet of the demo workbook for the documentation screenshots (#535): a `screenshots` input runs `ci/Export-DemoScreenshots.ps1` on the Excel runner, which exports each sheet of the checked workbook as a PDF page, read-only and without the clipboard, and a Linux job renders the pages to PNG with a manifest of their source commit and Excel build. Pull-request runs are unchanged. The first page of nine sheets is published as `assets/demo-*.png` (run 47889189119, Excel 16.0 build 20729), losslessly re-encoded by `tools/demobuild/select_screenshots.py`, with alt texts, provenance, wiki placement and the regeneration steps in `docs/visuals/demo-screenshots.md`.
- The Parameter Effects sheet (#256), on the Explorer's family table: choose a distribution and one of its parameters, and four curves take four editable values of it while the other parameters stay at their base values. Density and cumulative function are drawn on one x axis and one scale (columns for a discrete family), and a table gives each curve's mean, standard deviation, skewness and P(X > mean + 3 sd), with a line on what the parameter does. The moments are the closed forms written in the sheet and read "undefined" or "infinite" where they do not exist; the curves are the library's. `ci/Test-ParameterEffects.ps1` checks the table, the window and five grid points of each curve against mpmath references in Excel (the moments integrated or summed from the density, not the sheet's closed forms).
- The Comparison sheet (#257), Excel vs VBA vs Python: the 29 cases of the Excel comparison study, each with its live Excel formula, its library call and the SciPy call with the same inputs and tail, and the correct digits and grade of each against the study's 50-digit mpmath reference. Excel is graded like the others, never used as the reference. The SciPy values are stored with their versions, so no Python is needed; the code of a case can be pasted into an optional =PY() cell, which is graded the same way. `ci/Test-Comparison.ps1` checks the formulas, the digits, the grades and the inputs in Excel and records what that Excel returned for every case, with its build.
- The Tails sheet (#258), Extreme Tails and Numerical Limits: 13 scenarios (the upper tail of eight families and the log-mass of five discrete ones), each a ladder of points from the body of the distribution to beyond 2.2E-308, the smallest positive number an Excel cell holds. For each point: the library's direct survival or `LogPMF`, the alternative (`1 - CDF`, or `LN(PMF)`), their correct digits against an mpmath reference at 60 digits and a status that tells cancellation (`1 - CDF` equal to 0 while the tail can be stored) from underflow (a true value below the Double range). Two charts, of the correct digits and of log10 of the values against the depth of the tail, draw the limit of the Double range. The references are stored, never `1 - CDF`, and the unit tests recompute them by another method. `ci/Test-Tails.ps1` checks the ladder, the digits, the statuses and their colours in Excel and records what that Excel returned at every point.
- The Discrete sheet (#259), Binomial and Poisson counts: n independent trials with probability p, or events at a constant rate over an exposure (mean = rate x exposure); the default counts the defaults of 100 independent loans with probability 2% each, and its Poisson counterpart. For a threshold k the sheet gives P(X = k) and its four readings, at most k, fewer than k (P(X <= k - 1)), at least k (P(X > k - 1)) and more than k, each with its own call and the boundaries k = 0 and k = n stated; the quantile Q(q) with F(Q - 1) < q <= F(Q), the inequalities that define a step; the formula of every result beside it; a table of every count in a window around the mean; and two charts, the mass with the counts from k up in front and the cumulative function with the quantile and q. `ci/Test-Discrete.ps1` checks nine cases (boundaries, a step boundary, a mean of 500, a far quantile) against mpmath references in Excel, row by row, with invalid inputs and the reset; the unit tests recompute the references with exact fractions and a Decimal series.
- The Risk sheet (#260), Risk Applications: a position's loss over a horizon (positive when money is lost, in the currency of the position; independent days, so the volatility grows with the square root of the horizon) under a Normal and a Student t with the same mean and variance (scale sd sqrt((nu - 2) / nu), which needs nu > 2; with nu <= 2 the variance is not finite and the sheet says so). For a confidence level it gives the value at risk, the confidence-level quantile of the loss, and the expected shortfall, the mean loss beyond it, under both models; the probability of a loss above a threshold under both; and the count of defaults of n independent loans, its quantile and the loss it implies. The formula of every result is written beside it, a line reads the two models side by side, and two charts draw the two densities with each VaR and the two exceedance probabilities on a log scale. `ci/Test-Risk.ps1` checks seven cases against mpmath references in Excel, row by row, with fifteen invalid inputs and the reset; the unit tests recompute the references by numerical integration, a direct Binomial sum and SciPy.
- The Diagnostics sheet (#261), Errors and Diagnostics: any of 28 public functions called with any arguments (an invalid probability, a negative shape, a text or an empty cell included), with the value returned, its kind, the Status the library writes (read through `DiagnosticsStatus`, a function of the sheet's VBA module that makes the same call from VBA), what they mean, what to do, the domain of the function and the arguments Excel converted before the call; a chart of the function across a sweep of its first argument, with a gap at each error; and a case table of 30 calls, each with the outcome the documentation gives it and the rule that gives it (valid calls, natural limits, values outside the Double range, calls refused on purpose with `#NUM!`, a text and an empty cell), checked As documented or UNEXPECTED. `ci/Test-Diagnostics.ps1` checks every call, eight trials typed into the sheet, invalid inputs, the Excel state and navigation after them and the reset in Excel; the unit tests check every cited rule against the manual and every expected Status against the library's messages.
- The Distribution Explorer workflow builds and checks the Tails sheet in every run, a change to the release branch too, so the workbook under test is the one that ships. A workbook with the Diagnostics sheet and the Tails sheet left unbuilt made Excel stop with an access violation in another sheet's macro in 6 runs out of 7; with the Tails sheet built, none of 3 did. The cause inside Excel is not known. When the job fails, `ci/Show-ExcelCrash.ps1` prints what Windows recorded about an Excel crash.
- Home and README of the demo workbook (#253) are written at build time, after the other sheets, by `tools/demobuild/Evolve-Home.ps1` from the plan of `tools/demobuild/home_plan.py`. They no longer describe a development shell with placeholder sheets. Home states what the workbook shows and that it does not validate the library, the version and commit of the package, what it needs (Microsoft 365 or Excel 2024 for Windows, macros, unblocking a downloaded file, no Python), how to use it, a colour legend whose labels are formatted as the roles they name, and a link to every sheet. README gives the conventions, the build (library version, source commit, how the package is made, the Excel that wrote it) and the validation and limits, with the tested Excel and what is not tested. `ci/Test-DemoPackage.ps1` checks the commit README gives against the manifest and that no field is left unfilled.
- The Ribbon's Reset inputs (#253) acts on the active sheet only. It is labelled *Reset inputs*, no longer *Reset Explorer inputs*, and is disabled on Home and README, which have no inputs; there it used to reset the Explorer. `Workbook_SheetActivate` asks the Ribbon to read its state again when another sheet becomes active. `examples/demo/RIBBON.md` documents every control, callback, enabled state and Go to target. `ci/Test-ExplorerUI.ps1` also checks, through the real Ribbon, that Reset inputs is disabled on Home and README and enabled on a sheet with inputs, that Go to still reaches a renamed tab, and that an entry whose sheet was deleted shows its message and changes nothing. The template's Ribbon part changes with it, and its digest in `.github/binary-allowlist.json`.
- The Excel tests of the demo sheets wait while Excel is busy. Each value they type runs the sheet's macro and a recalculation; a write that comes while Excel is still busy is rejected (`RPC_E_CALL_REJECTED`) and is now tried again, every half second for up to five minutes, as the Evolve scripts already do. A rejected write stopped the Probabilities test in the integration run of #474.
- The round-trip verdict of the Probabilities sheet (#483) no longer reads 1.1 or -0.1 in the probability cell as "End of the support", nor an error as a confirmation. It names, in this order: an input the status refuses; a p that is not a number from 0 to 1; p at 0 or 1; and a quantile, F(Q) or F(Q - 1) the library could not compute, as an error. For a discrete family the lowest count of the support comes from the family table, so F(Q - 1) is no longer read through `IFERROR(..., 0)`. `ci/Test-Probabilities.ps1` checks each outcome in Excel, including the error branches: it puts #N/A in place of the quantile, F(Q) or the round-trip difference. The note in F12 states the rule.
- The demo workbook's handlers leave Excel as they found it when they fail (#482). The input handlers of the Explorer, Probabilities, Parameter Effects and Diagnostics sheets saved the state of Excel's events only after setting their error handler. An early error then turned events off for every open workbook; the Diagnostics handler turned them on whatever they were. Each now saves the state first and restores it. The six routines that set number formats and input messages protect their sheet again on error. `tests/test_demo_handlers.py` refuses a handler set before the state it restores, a routine that forces events on, and an unprotected sheet without an error path that protects it again. `ci/Test-HandlerErrors.ps1` induces two errors in the Explorer's handler with a second workbook open, each after a routine has unprotected the sheet (the input messages, then the number formats, where the handler used to fail before saving the events state), and checks events, screen updating, calculation, protection and the other workbook.
- The Evolve scripts of the demo workbook copy a format again when Excel refuses to paste it. The Windows clipboard is shared with every program on the runner, and twice in a row a paste of formats was refused mid-build (`Unable to get the PasteSpecial property`), in two different scripts. Each copy and paste is now tried up to five times.

- The Probabilities and Quantiles sheet (#255), built on the Explorer's family table: for any of the 16 distributions, P(X <= a), P(X > a), P(X <= b), P(X > b), P(a < X <= b) (taken in the tail that keeps its digits), the quantile at p, F(Q(p)) with a round-trip verdict and a chart that shades the two regions (columns for a discrete family, whose conventions are stated on the sheet). `ci/Test-Probabilities.ps1` checks 112 mpmath cases in Excel. Above p = 0.999 the library's quantile contract has ended and the sheet says so: the Normal and Lognormal quantiles at p = 1 - 1E-12 differ from the reference by about 1E-9 relative.

- Add the registration module, adapted from an earlier one by the same author, and automatic Explorer startup, with complete worksheet function descriptions and argument help (Refs #329).

- Added the source-built development demo shell (#253), with Home, reserved
  thematic sheets, README, workbook-scoped Ribbon navigation and macro-disabled
  links. Desktop Excel acceptance is pending; this is not a release asset.

- One statement of what every public function returns on bad input, in `docs/PUBLIC_API.md` (#331), generated from a survey that calls each function with each kind of input in Excel (`benchmark/error_behavior/`, study export `erb_survey`): `#NUM!` for a parameter outside its domain or a value that is not a finite number, `#VALUE!` for a text, zero for an empty cell. A generated battery in the VBA suite, `Test_Core_ApiErrorContract`, checks every public function at every regression, and a Python test fails when a new public function has no row. Three differences between functions that the survey found are listed as not settled (#418).
- A map from Excel's distribution functions to the library's, in `docs/PUBLIC_API.md` and linked from the README's quick start (#330): for each Excel function, the `K_STATS_` call that replaces it, what differs in argument order, parameterization or tail, and an example. Both formulas of every example were evaluated in Excel and the library's value is checked against 60-digit arithmetic; the page is generated from those observations (`benchmark/excel_function_map/`, study export `xfm_examples`). Measured on the way: Excel rounds a fractional degree of freedom down in its Student t, chi-square and F functions, and the library uses the fraction.
- A profile of the public Gamma call and of the Gamma inverse solver, measured in Excel (#348): `benchmark/gamma_call_profile/`, study export `gcp_profile`. A public Gamma, Chi-square or Poisson probability takes 0.006 to 0.09 ms on the runner, about a tenth of the figure the README carried from an earlier run; no layer between the wrapper and the series costs more than 8 microseconds. The inverse solver takes 20 to 53 iterations at shapes 0.01, 100 and 10,000, which is #415. No production source changes.
- The library modules are in `src/modules/`, beside `src/workbook/` (#438). Import them from there ([INSTALLATION.md](INSTALLATION.md)); the release bundle holds them at `src/modules/` too. The module names, their code and the public API are unchanged. The evidence records, the policy, the inventories and the checks name the new paths; the records of the closed studies keep the paths of the commits they measured, and their replays read those commits.
- `tools/Sync-PROBDIST-VBA.ps1`, with `Sync-PROBDIST-VBA.cmd` and `Sync-PROBDIST-VBA-Downloads.cmd`, adapted from an earlier synchronization tool by the same author (#438): imports the library, the Explorer modules and the ThisWorkbook code into a workbook in desktop Excel, as a production or a development workbook (with the regression module), into a workbook you have or into a new one saved from the template; double-clicking the `.cmd` builds `test-results/Probability-Distributions-Development.xlsm`. The `Distribution Explorer` workflow checks it on the Excel runner.
- Two static checks of the VBA source, `check_vba_identifiers.py` and `check_vba_calls.py` (#291): an undeclared assignment, a call to a missing procedure, a keyword used as a name, a wrong number of arguments and a qualified call to a `Private` procedure are now found before Excel compiles the project. Ported from the repository template.

### Changed

- The documentation, the code comments, the demo workbook and its macro-free template no longer name the repository the workbook template comes from, nor the repository templates and the registration module that several tools, checks and modules were adapted from (#540): the README sheet says only that the layout follows a workbook template by the same author, and the copy of that repository's license in `examples/demo/reference/` is removed, since the adapted parts have the same author. The layout, the styles, the Ribbon and the navigation are unchanged.
- The Excel record, the export manifest and the documents name an Excel runner by an alias, `excel-runner-a` or `excel-runner-b`, never by its machine name (#491). `ci/Run-ExcelVbaTests.ps1` and `ci/Export-ExcelGrids.ps1` write the name the runner is registered under only when it differs from the machine name, and `self-hosted-excel` otherwise; a manual run writes `local`. A new static check, `tools/check_machine_names.py`, fails when a tracked file holds a machine name.
- Aligned the demo with a workbook template by the same author: its style table and
  theme, its page, its sectioned navigation bar with the Navigation bar toggle,
  its Go to split button and callback names, tab colours per role, sheet
  protection and a locked workbook structure.

- The source of the Explorer workbook is in `src/workbook/` (#438): the macro-free template `PROBDIST_Template.xlsx` (the hand-formatted workbook as the workflow verified it, without its code), its Ribbon `customUI14.xml`, its workbook events `ThisWorkbook.cls`, and the demo, Explorer and registration modules, moved from `examples/demo/`. The library modules stay in `src/`, and no evidence binding changes: no regression or evidence workbook imports the workbook's modules. `examples/demo/baseline/` is removed.
- The Beta and F inverses are 7 to 528 times faster where the member of the pair `(x, 1 - x)` they solve for settles below the mean of its distribution: 0.03 to 0.12 ms per call in the measured Excel run, which is what they took before #35 (#359). `PROB_TryBetaInvRegularized` first runs Newton on the binary64 residual and compares the settled Double with its two neighbours; the pair loop of v1.0.0 answers only where the iterate is at or above the mean, or where the first loop does not settle. There, which includes an F inverse with degrees of freedom far apart, a call is 2 to 3 times faster and still takes 0.4 to 6 ms. On the reserved holdout no row moves away from its reference by more than 1.9E-15, and every contract of the main grid and of the consolidated holdout holds unchanged. One of the three registered cost rules failed, on one benchmark line, by 5%: the candidate is rejected by its own registration and adopted by a written decision, both in `benchmark/f_inverse_large_df_study/cost/RESULT.md`.
- `PROB_TryBetaContinuedFraction` takes its stop as an optional argument; omitted, it is the stop it had.
- Study exports `bic_baseline` and `bic_holdout`.
- The Accuracy Gate no longer repeats its full proofs on a tree that a full, successful run has already verified (#386). Such a run records the tree it checked out; the push after a merge, and integration and sync pull requests, then run the live checks only. Any doubt selects the full proofs. The rule and the cases that always run in full are in `docs/VERIFICATION_DEPTH.md`.
- `release/1.0.1` is the active release branch after the v1.0.0 release: task pull requests and Dependabot updates target it. `release/1.0.0` stays as history.
- The issue audit requires a start date on every open issue, not later than its target end date (#404).
- The README header follows the badge layout of my other repositories (#402): environment, release, evidence and license in the first row; activity, traffic, downloads, open issues by priority and stars in the second. The three evidence badges are still generated from committed records; they now read `N/N PASS` in one green.
- The VBA layout check (`tools/format_vba.py`) asks for one blank line after a procedure's `End` statement, as the house style does; it asked for two (#516). Every tracked module is rewritten that way, in a commit of white space only: `benchmark/vba_code_identity.py` proves each module's code identical to the commit Excel executed. The generators of the suite drivers (`benchmark/_harness_timing.py`, `benchmark/_harness_studies.py`), of the error-contract battery and of the #307 route block emit the new layout, and the committed layout baseline is deleted: every module is in layout.
- The Excel floor comparison of #493 now includes the 178 rows whose arguments need more than 15 significant digits: the exporter passes such an argument to both formulas through a cell, as a user would, and checks that the cell holds it exactly. Of the 178 points 163 are not inferior to Excel and 12 are not compared (Excel returns an error); the one point still behind Excel, a Beta inverse at shapes 0.0002 and 3E-5 where one unit in the last place of p moves the quantile by 6.0E-13, is recorded against #518. The README states the result of the comparison, generated by `floor_check.py`, in place of the 29 cases of `benchmark/excel_comparison/`.
- 32 main-grid copies of the `beta_f_unbalanced` study rows kept the references of before #159, off by up to 1.8E-12 at the binary64 arguments; they now hold the study grid's references, each change recorded in `benchmark/study_reference_rebase.csv`, and `benchmark/sync_study_copies.py --check` keeps them aligned in the evidence suite (#493).
- The balanced Beta CDF and survival are held to the same 1E-13 guarantee as every other forward probability (#175). They had their own, 2E-13, because the factor of the incomplete beta lost up to 1.38E-13 below a + b = 1000; with the Loader factor of #175 the modelled worst over the balanced domain is 1.42E-14 and the worst Excel observation 1.53E-14. Their measured targets are unchanged.
- Source comments that the code or the measurements contradicted are corrected (#400): the scaled gamma pair needs about 1.5 times the series' terms, not 1.32 (67921 against 45946 at df 1E8); the Student t continued fraction loses accuracy from df of about 1E5, not 1E6; the Chi-square cap is described as the end of the measured range, since how far the routed P and Q of #314 reach above it is not measured; the comment of `PROB_IBETA_LOADER_MIN_SHAPE` states the rule of #175. The unused constant `PROB_SQRT_TWO_PI` is removed from `M_STATS_PROBDIST_NORMALFAMILY`.
- When an Excel call that the demo build or test scripts retry while Excel is busy is given up, the script now writes the exception type, its HResult, the inner exception and the attempt before rethrowing (#507). The first attempt of the Explorer `excel` job stopped with `RPC_E_CALL_REJECTED` within seconds although the wrapper retries that error; the log is to show why.

### Fixed

- The demo workbook uploaded by the Distribution Explorer workflow was not the file its reports named (#262): the save check of `ci/Test-DemoPackage.ps1` saved the delivered file in place, after every other check had hashed it. The file also kept the runner's absolute folder and the author and last editor in its document properties. The save checks now run on a copy and confirm that the delivered file is unchanged; `tools/demobuild/Clear-PackageMetadata.ps1` removes the folder, the author, the last editor and the last print date from the package after the last Excel save and before every check; and `tools/demobuild/check_delivery.py` fails the run when a report is not PASS, names another SHA-256, or when the file holds a path, a person, an external link or a data connection.
- `K_STATS_F_InverseCumulative` and `K_STATS_Beta_InverseCumulative` at probabilities within 2^-54 of zero whose quantile is above 1/2 (#361). There the beta inverse ran its routine from before #35, which formed the small member of the pair as 1 - U: the F quantile was off by up to 1.1E-8, and the solver did not converge at p = 1E-200 or 1E-300 at large shapes, on both of its paths. At p = 1E-15 with shapes 1E12 and 2 a Newton step overflowed and the call returned #VALUE!. The small member is now re-solved on its upper tail, a loop that does not settle starts again with Newton steps on the logarithm of the tail, and an overflowing step bisects. On 417 points measured in Excel (`benchmark/beta_inverse_tiny_tail_correction`) every call returns, within 3E-15 of the reference, and every call that already converged off that regime returns the same bits.
- Printing the demo workbook (#253): every sheet but the Explorer printed the dark band of column A under the navigation bar, and the Discrete sheet printed 23 blank pages of formatted empty rows. The build now gives each sheet a print area from column B to its content, following spilled tables as they grow.
- Where the two shapes sum to at most 0.25, `K_STATS_Beta_InverseCumulative` settled some units of p away from the nearest Double and could be less accurate than Excel (#518): on 200 points measured in Excel, 58 were, and 198 were more than one Double from the nearest. The quantile is now polished with a Newton step on the matched tail computed in pairs of Doubles. On the same points every value is the nearest Double or a neighbour and none is less accurate than Excel; the floor point recorded against #518 is no longer behind Excel. There the call takes about 7 times as long at the median (about 0.5 ms). `K_STATS_F_InverseCumulative` with degrees of freedom summing to at most 0.5 goes through the same code. Near either end of the interval the tail is computed as before the fix, because the direct form does not converge there; four such quantiles join the main grid. Two earlier rules were rejected by their registered acceptance rules, one on accuracy and one on cost; all three are in `benchmark/beta_inverse_small_shape_fix/`, `benchmark/beta_inverse_pair_polish/` and `benchmark/beta_inverse_one_step_polish/`.
- Excel jobs of different repositories no longer run together on the shared runner machine (#524). Each job on the Excel runner takes a machine-wide lock after its checkout (`ci/ExcelRunnerLock.ps1`), waits while another job holds it, takes over a lock whose job is gone, and releases it in a last step that always runs. A job that finds Excel open waits and then fails; it does not close it. On 2026-12-05 one job failed four times at four different steps while other Excel jobs ran on the machine.
- Far from the mean, `K_STATS_Hypergeometric_PMF` was less accurate than Excel (#496): on 69 points measured in Excel, 10 were, and the worst error was 6.6E-13 relative. The mass is a product of two Binomial masses over a third at the sampling fraction n / N; the fraction and the three logarithms are now pairs of Doubles carried to one exponential. On the same 69 points the worst error is now 2.0E-15 and no point is less accurate than Excel, which is off by up to 1.1E-12 there and returns a wrong value at `HYPGEOM.DIST(1341, 3333, 12345, 77777, FALSE)`. `K_STATS_Hypergeometric_Cumulative` and `K_STATS_Hypergeometric_Survival` start their sums from this mass and change in the last digit at 14 certified points, none further from its reference by more than 3.2E-16. `benchmark/hypergeometric_pair_study/RESULT.md` holds the measurements.
- Far from the mean, `K_STATS_NegativeBinomial_PMF` and `K_STATS_Geometric_PMF` were less accurate than Excel (#504): on 100 points measured in Excel, 10 of 52 Negative Binomial points and 16 of 48 Geometric points were, with worst errors of 3.9E-13 and 1.2E-13 relative. The Negative Binomial mass is a Binomial mass times r / (r + x), and the Geometric mass is p (1 - p)^k; the logarithms that carry them are now pairs of Doubles taken to one exponential. On the same points the worst errors are now 8.7E-16 and 4.2E-16 and no point is less accurate than Excel, which is off by up to 5.9E-13 there. The mass at a count of zero, the two LogPMF functions and the cumulative, survival and inverse functions are unchanged. No contract is tightened.
- Beyond `|t|` = 16 with fewer than 1E5 degrees of freedom, `K_STATS_StudentT_Survival`, and `K_STATS_StudentT_Cumulative` at the negative argument, were less accurate than Excel (#365): on 132 points measured in Excel, 60 were; the library's error was above 1E-13 at 17, and 4.6E-13 relative at worst. On the same points the worst error is now 9.9E-16 and no point is less accurate than Excel, which is off by up to 1.2E-12 there. The tail there is half of an incomplete beta whose prefactor has a logarithm of the size of t^2 / 2; that logarithm, the two beta arguments and the continued fraction are now pairs of Doubles (`PROB_TryStudentTTailPair`). Results for `|t|` up to 16 and for 1E5 degrees of freedom or more are unchanged. Ten regression assertions (`Test_TF_StudentTFarTail`): the regression has 3,077 assertions, the fast suite 2,133. No contract is tightened.
- From `A + B` = 1E5 the incomplete beta lost the last digits, and the cumulative and survival functions of the Beta, F, Binomial and Negative Binomial distributions were less accurate than Excel (#495): on 168 points measured in Excel, 89 were; the library's error was above 1E-13 at 70, and 2.6E-11 relative at worst. On the same points the worst error is now 1.1E-15 and no point is less accurate than Excel, which is above 1E-13 at 38 of them. The continued fraction in one Double stopped short of its limit, and the factor was taken at rounded arguments. The two arguments, the logarithm of the factor and the continued fraction are now pairs of Doubles there (`PROB_TryBetaRegularizedPair`, `PROB_TryFBetaPair`). Results with `A + B` below 1E5 are unchanged. Eleven regression assertions (`Test_CN_BetaLargeShape`): the regression has 3,088 assertions, the fast suite 2,144. No contract is tightened.
- The release rule "Excel as the floor" (`CONTRIBUTING.md`) now calls the library inferior at a point only where Excel is closer and the library's relative error is above 1E-12; it was 1E-14 (#513). The cost per call does not decide above that floor, and is weighed below it. The change follows the measure of the cost of the pair routes (`benchmark/pair_route_cost/RESULT.md`), which take 7 to 350 times as long per call. On the floor grid of #493 the only points inferior to Excel are now those of `NormalStandard_InverseCumulativeFast`, an approximation by design.
- `CONTRIBUTING.md`, "Excel as the floor", carries the measured comparison with Excel: one row per family, generated from the exported floor grid by `benchmark/excel_function_map/floor_check.py`, whose `--check` fails when the table is not current.
- The Poisson, Binomial, Negative Binomial, Hypergeometric and Geometric mass functions and the Gamma, Chi-square, Beta, F and Student t densities take their pair route only where it is needed (#513): where the logarithm of the result is 60 or more in size, or the shape is 1E4 or more (1E3 for the F, Gamma and Chi-square densities). Elsewhere the route in one Double answers again, as before #498, #501, #496 and #504, at a fraction of the time; it is within 1E-13 there. The Hypergeometric cumulative and survival follow the mass at their anchor.
- Far from the mode, `K_STATS_Beta_Density`, `K_STATS_F_Density` and `K_STATS_StudentT_Density` were less accurate than Excel (#501): on 114 points measured in Excel, 39 were, and the worst error was 1.7E-12 relative. `K_STATS_F_Density(6, 300, 900)` was off by 1.3E-13 where `F.DIST` is within 1.6E-14. The large terms of each density are now formed as pairs of Doubles and carried to the exponential: the two deviances of the Beta and F densities with their means, the Beta arguments of the F density, and, for the Student t, Loader's form, which has no log-gamma. On the same 114 points the worst error is now 7.5E-16 and no point is less accurate than Excel. The same route serves the densities at shapes up to 1E20: on the certified grid the worst error there fell from 1.8E-6 to 4.4E-15, with the contracts unchanged. The cumulative, survival and inverse functions keep their results. `benchmark/density_pair_study/RESULT.md` holds the measurements.
- Far from the mean, `K_STATS_Poisson_PMF`, `K_STATS_Binomial_PMF`, `K_STATS_Gamma_Density` and `K_STATS_ChiSquare_Density` were less accurate than Excel (#498): on 180 points measured in Excel, 57 were, and the worst error was 1.6E-12 relative. `K_STATS_Poisson_PMF(5600, 4000)` was off by 4.4E-13 where `POISSON.DIST` is within 5.1E-14. The deviance these functions exponentiate is now formed as a pair of Doubles and carried to the exponential, and in the Binomial the two means `N p` and `N (1 - p)` are pairs as well. On the same 180 points the worst error is now 1.2E-15 and no point is less accurate than Excel, whose own worst there is 2.2E-12. The cumulative and survival functions, the `LogPMF` functions and every other density keep their results. `benchmark/deviance_pair_study/RESULT.md` holds the measurements.
- The incomplete beta lost up to 5E-13 relative below a + b = 1000, where Excel is within a few E-15 (#175): `K_STATS_NegativeBinomial_Survival(118, 500, 0.85)` was off by 4.9E-13 and `K_STATS_Beta_Cumulative(0.333333, 50, 100)` by 1.3E-13. The factor `x^a y^b / B(a, b)` is now formed by the Loader decomposition whenever both shapes are at least 1/2, and the deviance it uses takes one logarithm of a ratio away from the mean. Every function on the incomplete beta shares the change (Beta, F, Student t, Binomial, Negative Binomial and their inverses), and so do the Beta, F, Student t and Gamma densities and the Binomial and Poisson mass functions. Measured in Excel on 329 fresh points: the worst incomplete-beta error fell from 1.0E-12 to 4.4E-14, the points less accurate than Excel from 165 to 26, and the twelve points of the issue are within 5.1E-15. `K_STATS_Beta_Survival(0.82, 2.7, 3.4)` (#163) measures 1.8E-16. Three points became less accurate than Excel, at most 2.2E-14. Five densities and mass functions far from the mean at large arguments remained less accurate than Excel above 1E-13 after this change; #498, above, corrects them. Results change in the last digits wherever these routes answer.
- The Student-t survival and cumulative lost up to 3.16E-12 relative below df = 1E5, above their 1.3E-12 guarantee, at `t` near 2 and 3 for df from about 42000 up to 1E5 (#365). For df from 1999 and `|t|` up to 16 the beta argument is now formed directly, as #213 did above df = 1E5: 278 rows measured in Excel are within 2.9E-14, and the step across df = 1E5 fell from 3.16E-12 to 6.4E-15. After #175, rows above 1E-13 remain only for `|t|` above 16 (up to 3.1E-13), within the guarantee; `benchmark/numerical_limitations.csv` records them. The cost per call of the new route is not measured.
- A discrete quantile could return k + 1 when the probability was exactly a step of the cumulative function, F(k) = q (#467): `K_STATS_Binomial_InverseCumulative(0.75, 2, 0.5)` returned 2 instead of 1. Above 0.5 the search compares the survival value with 1 - q, and a survival value computed one unit in the last place above 1 - q failed the test. The five discrete inverses (Binomial, Poisson, Geometric, Negative Binomial, Hypergeometric) keep their strict search and now end with one check: the count below is returned when q lies on its step, within a relative 1E-12 of the step value (the computed tails carry errors of a few units in the last place, up to about 3E-13 on the accuracy grid) but never more than 2^-10 of the step itself, so a distribution with finer steps, such as a Geometric with p = 1E-14, keeps the strict answer. The answer moves by one count at most. `Test_DS_InverseStepTies` checks 16 probabilities that are exact steps, three Geometric quantiles with fine steps and 69 round trips `InverseCumulative(Cumulative(k)) = k`.
- The step-tie window of #467 was too wide (#484): `K_STATS_Geometric_InverseCumulative(0.5000000000001, 0.5)` returned 0 instead of 1, because a target 1E-13 above F(0) = 0.5 lay inside a relative 1E-12 of the step. The window is now the error of the comparison, not a share of the target: 16 machine epsilons on the scale of q (about 3.6E-15 at q = 1), still capped at 2^-10 of the step. Below 0.5 the tail compared is the cumulative value itself. Above 0.5 the search compares the survival value with 1 - q, which is exact, and the tie is now also taken when the cumulative value lies within the window of q: the two kernels add up to 1 within 1.75 epsilons on the accuracy grid, but not where 1 - p is rounded, and the Excel run of the first candidate returned 5 for `K_STATS_NegativeBinomial_InverseCumulative(K_STATS_NegativeBinomial_Cumulative(4, 3, 0.4), 3, 0.4)`. The extra check costs one tail evaluation, above 0.5 only, and is skipped where the step caps the window: there the cumulative value near 1 cannot resolve the step, and `K_STATS_Geometric_InverseCumulative(0.999999, 1E-10)` must stay 138155105572. A target more than the window away from a step keeps the strict answer, so `BINOM.INV` parity holds where Excel's value is exact; a step taken from another implementation, such as `BINOM.DIST`, that differs from the library's by more than the window is not treated as a tie. `Test_DS_InverseStepWindow` checks the #484 case and, for each of the five inverses on both branches, a step, its two adjacent Doubles and the step plus 1E-13, and the fine-step Geometric above (42 assertions). The Excel test runner no longer fails to write its record on a host whose .NET Framework predates 4.7.1, where `RuntimeInformation.OSArchitecture` is missing; it falls back to the 64-bit flag.
- A standard deviation that is not a number returned `#VALUE!` from the Normal and Lognormal functions, where every other invalid parameter returns `#NUM!` (#331). Only VBA code can pass such a value; a worksheet cell cannot hold one. It now returns `#NUM!`.
- Comments in three modules said the loss of #35 was open, and one said a kernel had no caller (#400). The source they describe was already correct.
- The documents, the site and two images described the state before the v1.0.0 release (#394). The site and the README now link the release; `SECURITY.md` names the supported version; `RELEASING.md` and the installation guide describe the user-manual PDF as a release asset whose checksum is in the release notes; the v1.0.0 implementation plan is marked as history; the distribution map and the decision guide say "released in v1.0.0".
- The limitation "Student t just below 1E5" compared its measurements with a 1E-13 guarantee. The guarantee of that region is 1.3E-12: one of the three measured points is above it, the other two are within it. The released manual repeats the earlier wording in its section on recorded limitations.
- `benchmark/verification_depth.json` recorded the grid coverage with a transition debt that no longer exists; `docs/VERIFICATION_DEPTH.md`, `docs/EXCEL_VBA_CI.md` and `tools/README.md` miscounted controls, dispatch inputs and workflows.
- The README's list of direct survival functions used shorthand argument names; it now uses the declared ones (#399).

### Removed

- `assets/banner2.png` (#251), an unused 4.2 MB banner image that no page linked, replaced by `assets/banner.svg` and `assets/banner.png`.
- The `.gitignore` exception for the demonstration workbook, which v1.0.0 does not ship, and the empty `examples/` folder.

## [1.0.0] - 2026-11-15

The first release. It ships the six production modules in `src/`: 112 worksheet functions over seventeen distributions, each held to a published accuracy guarantee and verified in Excel on the exact released source. The sections below are the history of the work that led to it, newest first.

### Release contents (#31)

- The release attaches the source bundle, its checksum and build-provenance attestation, and the user manual as a PDF.
- v1.0.0 includes no demonstration workbook. The one kept in `examples/` during development was removed: its embedded VBA was never checked against the released modules. The README and the landing page link the user manual in its place.
- Tested environment: Excel 16.0, 64-bit, on Windows. The retained record is from build 20710; build 20430, which produced the earlier evidence, gives identical exported observations. 32-bit Office is untested.

### The audit's open items, verified (#222)

- The maintainer read in the repository's settings what the audit's token could not: no open code-scanning, Dependabot or secret-scanning alert; the six Actions settings as the baseline states them; the `analytics` environment restricted to `main`; no collaborator. `docs/SECURITY_DEPENDENCY_AUDIT_2026-11-15.md` records each, and the changes to audited paths since its baseline.

### A second Excel runner, and the same results on a second build (#295)

- `excel-runner-b` (Excel 16.0 build 20710, 64-bit) is the reference Excel runner from 2026-11-15; `excel-runner-a` (build 20430) stays as a spare. `docs/EXCEL_VBA_CI.md` lists both; only one carries the `excel` label at a time.
- Before the change the same commit was run on both: 2,007 of 2,007 assertions on build 20710, and an export of the main grid and the holdout identical, byte for byte, to the retained one from build 20430. `benchmark/excel_build_comparison_2026-11-15.json` records it as an observation, not as certification evidence. The user manual's environment chapter mentions it.
- The hardened set-up is applied on the new runner and tested by a restart with a job waiting: the logon task brought the runner back and the job ran. Automatic logon is not set up, so a restart needs one sign-in; the guide says so.
- Git for Windows is now among the runner's requirements, with a troubleshooting entry: without it the checkout downloads an archive that leaves out `.github`, and the run stops before Excel starts.

### The manual's examples are asserted in Excel (#263)

- `Test_DS_ManualExamples`: 45 assertions that call every formula the user manual shows in chapters 4, 5, 7, 8 and 9 and compare the result with the printed figure, to half a unit of its tenth digit; the three `#NUM!` cases, the two exact identities and the diagnostic message of section 9.5 are asserted as such. The regression has 2,007 assertions, the fast suite 1,063.
- `tests/test_user_manual.py` checks that every figure asserted there is printed in a chapter.

### README assurance block on the final evidence (#28)

- With no open blocker registered, the release line of the generated block no longer announces a list that does not follow: it says that none is registered and that certification and publication remain. A test holds both wordings.
- The readiness register is reviewed at 2026-11-15: every blocker resolved, release not certified.

### User manual (#263)

- `docs/user-manual/v1.0.0/` holds the source of the first user manual: fourteen chapters, about 10,000 words, built into a 32-page PDF with `build_manual.py` (pandoc and Chromium). It covers installation, calling conventions, every distribution with its parameters and limits, the error convention, eight worked examples, the two accuracy tiers with the guarantee by family, and every recorded numerical limitation.
- The build fails when a chapter names a function that `docs/PUBLIC_API.txt` does not declare or calls one with a number of arguments it does not accept; `tests/test_user_manual.py` runs the same check. `checks/example_values.py` recomputes every expected result with mpmath.
- The PDF is built and attached at the release; it is not committed.
### The reference generator and the main grid agree (#349)

- 111 of the generator's 1,519 rows were not in `probability_accuracy_grid.csv` as the generator wrote them. Each group was settled by deciding which side was right; `benchmark/GENERATOR_GRID_RECONCILIATION.md` gives the cause of each and `benchmark/generator_grid_dispositions.csv` the rows.
- Generator corrected, grid unchanged (41 rows): the Student-t medians are emitted under `exact_median`, the inverse-normal rows at `q = 1E-12` under `split_boundary`, 16 design points are formed in binary64 as the committed rows were, and 14 hard-coded inverse quantiles solved at decimal arguments are replaced by the roots at the Doubles.
- Grid corrected through `promote_grid_rows.py` (84 rows): the claim text of 39 rows follows the registry, and 45 references are replaced by the value at the exact binary64 arguments: 14 had been binary64 results printed to 25 digits, 4 were values at a decimal argument, and 27 differ beyond double precision. The largest move is 2.8E-14 relative, on `F_Cumulative(1.001, 1E6, 1E6)`; 24 of the 45 move below 2E-22. No observation changed and no verdict changed: every affected row stays inside its contract by a factor of nine or more.
- Two records that read the changed rows stay reproducible: the frozen #34 production predictions keep the references they were computed against, and the normal-tail record is regenerated by its own procedure with the reason.
- `benchmark/check_generator_grid.py` runs in CI and fails when a generator row is absent from the grid or held differently; `test_check_generator_grid.py` holds its fixtures.
### Security and dependency audit of the candidate (#222)

- `docs/SECURITY_DEPENDENCY_AUDIT_2026-11-15.md` reviews the 18 workflows, the pinned dependencies and the live settings at `074b800`. The audit of 2026-09-30 stays as it is.
- Fixed: Dependabot's pull requests no longer run on the self-hosted Excel runner. Its branches live in the repository, so the fork guard let them through and a proposed action or package ran on the Excel host before review. `tests/test_workflow_controls.py` requires the fork guard and the Dependabot guard on every job of that runner a pull request can reach.
- Five further findings are accepted with their reasons. They rest on one assumption, stated in the audit: every account with write access is trusted with the runner and the release path.
- The audit lists what it could not read: the open alerts, six Actions settings, the `analytics` environment's branch rule, the collaborators and the runner host.

### Every main-grid row has a contract (#22)

- The 27 main-grid rows without a contract are claimed: 18 F inverse and 9 Chi-square inverse rows of `envelope_domain`, by two contracts whose threshold is the 1E-12 inverse guarantee. Measured worst 2.15E-15 and 1.09E-15. `coverage_debt_v1_0_0.json` is deleted and the gate runs the coverage check in strict mode: zero rows without a disposition.
- Main grid: three duplicated `validated` F rows removed, five `validated` F rows with a degree of freedom of 1E6 moved to `envelope_domain`, the eight Student-t medians moved to `exact_median` (absolute error, threshold zero). Consolidated holdout: eight F rows moved to `envelope_domain`. 180 contracts.
- The four F `validated` contracts no longer say that the 1E5 bound is enforced by `PROB_F_ValidateEnvelope`; production accepts degrees of freedom up to 1E10. The Student-t and Chi-square inverse `all` contracts state their domains.
- Seven exact-zero assertions on the Student-t median: the regression has 1,962 assertions, the fast suite 1,018.
### The workflows' rules are tested (#353)

- `tests/test_workflow_controls.py` holds the rules the workflows follow, each with a fixture that breaks it: actions pinned to a commit, checkouts without persisted credentials, top-level permissions without write and a list of the jobs that may write, a timeout on every job, concurrency on every workflow, hashed `pip` installs, one exact runner image and exact Python versions, and no duplicate YAML key in the workflows, Dependabot's configuration and the issue forms.
- Eleven jobs ran on `ubuntu-latest`; every hosted job now names `ubuntu-24.04`.
- The `traffic` job keeps the checkout's credentials: it pushes the daily snapshot with the job's own token and runs no repository code. It is the one listed exception.
- PyYAML 6.0.3 is added to the hash-locked `tools/requirements-lint-ci.txt`; `tests/strict_yaml.py` loads YAML and refuses a repeated key.

### Two limitations recorded for v1.0.0

- `numerical_limitations.csv` gains `BetaInverse.FarSideTinyProbabilityPairMember` and `IncompleteBeta.StudentTBelowLargeDF`, with what is measured and what is not. Their correction, and the cost of the Beta and F inverses, are planned for v1.0.2. The README names both under Current boundaries.
### A pull request does not repeat a certified Excel run

- `tools/select_excel_suite.py` chooses the fast level for a pull request whose head carries an Excel record for a candidate that is its ancestor, passed its complete regression with the policy's assertion count, and differs from the head in no path that can change the Excel run. Before, such a pull request ran the full suite a second time, 30 to 50 minutes on the one runner. Anything the record does not certify stays full, and the run after the merge is always full.

### Gamma and Chi-square representability: the parent's inverse counterexamples (#11)

- Three assertions hold the inverse counterexamples of the parent issue: `K_STATS_Gamma_InverseCumulative(0.912063476068496, 1E-4, 1E100)` returns 1.00000000000068E-300 and its cumulative returns the probability; `K_STATS_ChiSquare_InverseCumulative(0.92824867943255, 2E-4)` returns a positive subnormal, not zero. The forward counterexamples were already held. The regression has 1,955 assertions, the fast suite 1,011.

### Student-t above |t| = 8 at large df: result (#213)

- Accepted in Excel. The survival at the Double above 8 is within 3.4E-15 at df 1E5 to 1E8, where it was wrong by 4.3E-13 to 7.8E-10; it no longer rises across the seam; the inverse near `q = -8` at df = 1E7 is within 1.2E-15, where it was 1.29E-12 off. No observation of the main grid or of the consolidated holdout changed. Record: `benchmark/student_t_large_df_study/ABOVE8_RESULT.md`.
- `numerical_limitations.csv`: `IncompleteBeta.StudentTLargeDFFarTail` and `StudentT.LargeDFSeamMonotonicity` state the new measurements; the break across `df = 1E5` remains.

### Student-t above |t| = 8 at large df: candidate (#213)

- For `df >= 1E5` and `|t| > 8` the Student-t tail forms the small beta argument `t^2 / (df + t^2)` directly and evaluates the incomplete-beta continued fraction at its complement as an exact pair of Doubles (`PROB_TryBetaLowerNearOne`, new in SPECIALFUNCS). Where that declines, the previous route answers. Nothing changes for `df < 1E5` or `|t| <= 8`. The verdict is that of the Excel wave of this commit.
- Ten assertions (`Test_TF_StudentTAboveEight`): the regression has 1,952 assertions, the fast suite 1,008.

### Student-t above |t| = 8 at large df: registration (#213)

- The Student-t survival just above `|t| = 8` for `df >= 1E5` is wrong by 4E-13 to 8E-10 relative in the committed seam export, and the inverse near `q = -8` at `df = 1E7` by 1.3E-12. The cause is the conditioning of the incomplete-beta continued fraction in an argument within 1E-5 of one, not the prefactor. `benchmark/student_t_large_df_study/ABOVE8_PREREGISTRATION.md` registers the rule, 32 new rows of regime `above8` and the acceptance rules, before the Excel wave.
### README shows the social preview image

- The image at the top of the README is now `assets/social3.jpg`, the one set as the repository's social preview, so the two match. `assets/Home2.jpg`, which it replaces, is removed.

### Beta inverse, pair reconstruction: probabilities within 2^-53 of zero (#35)

- With the candidate, `K_STATS_Beta_InverseCumulative(1E-20, 100, 2)` returned `#VALUE!` and `K_STATS_Beta_InverseCumulative(1E-200, 1000, 1)` did not converge: the quantile is above 1/2, so the new rule solved for the other member, whose lower-tail target `1 - p` rounds to one. Both found in review of the pull request. A sweep of the Python model then showed the new rule unreliable across that regime. There, and where the evaluation at 1/2 fails, `PROB_TryBetaInvRegularized` now runs the routine it had before #35, unchanged. Everywhere else it is the accepted candidate. The pair reconstruction of #35 is therefore not corrected for a probability or complement below 2^-53 whose quantile lies on the far side of 1/2. Two assertions added: the regression has 1,942 assertions, the fast suite 998.

### Beta inverse, pair reconstruction: result (#35)

- Accepted on the production holdout: all 126 rows hold the registered rules in Excel. On the sixteen reserved F points the worst error goes from 1.56E-10 to 2.55E-15, on the far tails from 3.54E-9 to 1.77E-15. 39 observations of the main grid and 41 of the consolidated holdout changed; every contract holds unchanged. Record: `benchmark/f_inverse_large_df_study/production/PRODUCTION_RESULT.md`.
- **Slower.** A Beta or F inverse now takes 0.6 to 28 ms per call, 6 to 580 times what it took. I had predicted two to ten times. The README states the cost.
- The 66 Student-t rows return the same Doubles: at those arguments the Student-t inverse does not reach the changed routine.

### Beta inverse, pair reconstruction: candidate (#35)

- `PROB_TryBetaInvRegularized`, which serves the Beta, F and small-df Student-t inverses, solves for the member of the pair `(x, 1 - x)` that is at most 1/2, forms its Newton residual on the smaller probability tail with a continued fraction carried as pairs of Doubles, and settles when the two neighbouring Doubles bracket the root. Before, the F inverse with degrees of freedom far apart was wrong by up to 1E-8 relative. The verdict is that of `benchmark/f_inverse_large_df_study/production/PRODUCTION_PREREGISTRATION.md` and is recorded with the Excel wave of this commit.
- Seven assertions on the F inverse (`Test_TF_FInversePair`): the regression has 1,940 assertions, the fast suite 996.
- The cost benchmark times the Beta, F and Student-t inverses.

### Beta inverse, pair reconstruction: registration (#35)

- The production holdout of the tail-aware beta inverse is registered: 126 rows, exported once from the source before the change and once from the candidate, with rules on regression, the 1E-12 guarantee, the domain and the Student-t invariance. Addendum 1, written with the baseline in view and before the candidate was evaluated, leaves the Student-t rows to the invariance rules: 40 of them are outside 1E-12 in the current source, which is #22.
- Study exports `fip_baseline` and `fip_holdout`.

### Gamma inverse at the final scale: result (#14)

- The second holdout is accepted: its seven rules hold on all 525 rows
  (`benchmark/gamma_inverse_scale_study/RESULT_2.md`). In log space the
  worst relative error is 2.1E-16 up to shape 2 and 7.6E-15 above it.
- The four contracts of `scaled_quantile_from_underflowed_unit` meet their
  target of 1E-14.
- A Gamma inverse at shape 0.001 takes about 0.02 ms, where it took more
  than a second.

### Gamma inverse at the final scale: second registration (#14)

- The first candidate was rejected by its own seam rule: at five shapes the
  probes did not reach the crossover in Excel
  (`benchmark/gamma_inverse_scale_study/RESULT_1.md`). Its accuracy rules
  held on every row.
- A second candidate is registered in `PREREGISTRATION_2.md`, with a new
  holdout of 525 rows: `LogGamma(1 + A)` from the polynomial of #26 up to
  shape 2, and a seam probed out to 16,384 units in the last place.

### Gamma inverse at the final scale: production (#14)

- `K_STATS_Gamma_InverseCumulative` and `K_STATS_ChiSquare_InverseCumulative`
  form the quantile at the final scale. Where the unit-scale quantile is at
  most `exp(-40)` it is computed in log space together with the scale, so a
  unit quantile below the Double range no longer turns a representable
  result into zero or `#NUM!`. Above that the unit-scale solver answers as
  before, and its results do not change.
- In that branch `LogGamma(1 + A)` comes from the polynomial of #26 up to
  shape 2 (second candidate), not from `PROB_TryLogGamma1p`, which limited
  the first candidate to about 2.3E-14.
- A final quantile below every Double returns zero; one above returns
  `#NUM!`.
- Four contracts cover the regime `scaled_quantile_from_underflowed_unit`:
  quantile error and tail-probability residual for each of the two inverses,
  with 13 new main-grid rows. Tail-residual contracts can now be scored for
  the Gamma inverse.
- The Excel regression gains 11 assertions (1,933; fast suite 989).

### Gamma inverse at the final scale: registration (#14)

- A rule for `K_STATS_Gamma_InverseCumulative` and
  `K_STATS_ChiSquare_InverseCumulative` is registered in
  `benchmark/gamma_inverse_scale_study/PREREGISTRATION.md`, before its
  holdout is evaluated: where the unit-scale quantile is at most `exp(-40)`
  the quantile is formed in log space, once, at the final scale. No
  production source changes yet.
### Workflow timeouts and warning-free Python sources

- The `select` job of the Excel regression workflow has a timeout, and a
  test fails any workflow job without one.
- The docstring of `tools/check_links.py` is a raw string: it held an
  invalid escape sequence that Python 3.12 reports and a later version will
  refuse. A test compiles every tracked Python file with warnings as errors.

### Closing keywords kept out of commit messages

- Commit and squash messages reference issues with `Refs #N` only. A closing
  keyword in a commit made on a release branch acts when the branch reaches
  `main`, whatever the state of the issue by then.
- `tools/check_closing_keywords.py` fails a pull request whose commits use
  one, and prints the list an integration pull request carries in its body.
  Two commits already on `release/1.0.0` are recorded in
  `.github/closing-keyword-exceptions.json` with the action each needs.

### README: the assertions run apart from the regression

- The assurance block shows, next to the 1,922 assertions of the
  pull-request regression, the 13,005 declared for the study and slow
  production batteries that run on the Excel runner apart from it. The
  figure is the policy's count: the retained certification record covers
  the regression only, and the row says so.

### Fast Gamma route: production (#314)

- `K_STATS_Gamma_Cumulative`, `K_STATS_Gamma_Survival`, the Chi-square and
  Poisson equivalents and the Gamma and Chi-square inverses answer from a
  binary64 route wherever its result can be trusted, and from the
  double-double kernel elsewhere. A cumulative or survival that took 13 to
  400 ms takes 0.06 to 0.23 ms for shapes up to 10,000, in the measured
  Excel run (`benchmark/gamma_route_study/HOLDOUT_ROUTE_RESULT.md`).
- The routing holdout is accepted: its six rules hold on all 371 rows, with
  a worst relative error of 4.33E-15 against a bound of 1E-13.
- Accuracy is held to the guarantee tier: 1E-13 relative for the tails and
  1E-12 for the inverses. The route measured a few 1E-15 on its fit set. A
  result may differ from the previous one by a few units in the last place,
  and two results at adjacent arguments may be out of order by that much.
- Still served by the kernel, at its cost: an upper tail below the argument
  `Shape + 1` when the lower tail exceeds 0.9, results below 1E-290, the
  inverses for shapes below 0.01, shapes above 1E15, and shapes whose
  series needs more than 100,000 terms.
- The Excel assertions on the public tails are held to the guarantee tier.
  The assertions on the kernel's own entry points stay bit for bit.

### Fast Gamma route: registration (#314)

- A new routing rule for Gamma and Chi-square P and Q is registered in
  `benchmark/gamma_route_study/FAST_ROUTE_PREREGISTRATION.md`, before its
  holdout is evaluated: binary64 wherever its directly computed tail can be
  trusted, the double-double kernel elsewhere, with no shape ceiling. It is
  held to the guarantee tier of #327, including that policy's monotonicity
  invariant. No production source changes yet.

### Accuracy contracts for the positive-ratio regimes (#13)

- Six contracts make the region repaired by #13 visible to the accuracy gate:
  `positive_ratio_subnormal` for the Gamma and Chi-square densities and
  cumulatives, and `positive_ratio_hard_underflow` for the two survivals.
  Each is held to 5E-13 relative, registered before the Excel export.
- The main grid gains 54 rows in those regimes. No existing row changes.

### Slow production batteries apart from the pull-request regression

- `Test_PublicGamma_Integration`, the bit-level regression of the public
  Gamma and Chi-square surfaces, and `Test_GammaCF_CapAndXSeam`, the
  iteration cap and seams of the incomplete-gamma kernel, took 349 of the
  Excel regression's 383 seconds. They no longer run on a pull-request run.
  They run with the study batteries on every dispatched run and every export
  wave, as a declared class of their own (`production_batteries` in
  `.github/excel-study-policy.json`), and a failure stops the job before any
  grid is exported. A VBA change still cannot reach a release branch without
  them, because it needs an export wave.
- The regression policy therefore counts fewer assertions; the difference is
  the two batteries' count in the study policy.

### Harness timing of the Gamma sub-batteries

- `Test_CN_GammaSurvival` chains five batteries and took about 90% of the
  regression time as one line. Each battery now has its own `TIMING` line in
  the Excel log; the line of `Test_CN_GammaSurvival` holds only its direct
  assertions.

### Positive-ratio study: Amendment 1 (#13)

- The cumulative's precision recovery was registered again for the current
  incomplete-gamma kernel: recover only where the standardized argument was
  rounded, at 40 retained bits or fewer. A second holdout, with points never
  used before, confirmed all four registered claims. No production source
  changes yet; see `benchmark/positive_ratio_subnormal/AMENDMENT_1_RESULT.md`.

### Gamma and Chi-square: positive arguments that underflow (#13)

- `K_STATS_Gamma_Density`, `K_STATS_Gamma_Cumulative`,
  `K_STATS_Gamma_Survival` and the three Chi-square equivalents no longer
  treat a positive `X` as the support origin when `X / ScaleParam`, or `X / 2`,
  is too small for a Double. Example: `K_STATS_Gamma_Cumulative(1E-300, 1E-4,
  1E+100)` returned 0 and now returns 0.912063476068496; the density at the
  same point returned `#VALUE!` and now returns 9.12063476068505E+295.
- The two densities also recover precision where the standardized argument
  is a subnormal below 2^-1026, the cutoff measured and preregistered in
  `benchmark/positive_ratio_subnormal`.
- The two cumulatives recover precision where the standardized argument is a
  subnormal below 2^-1034 and its transform rounded: a quotient that does
  not multiply back to `X` for Gamma, an odd last bit of `X` for Chi-square.
  Example:
  `K_STATS_Gamma_Cumulative` at a ratio with 11 significant bits was off by
  1.6E-4 relative and is now within 1.5E-13. An exact transform keeps the
  direct path, which is exact for it. The rule is Amendment 1 of the study,
  confirmed on a second holdout (`AMENDMENT_1_RESULT.md`).
- Remaining limit: a rounded standardized argument between 2^-1034 and the
  smallest normal Double stays on the direct path and carries the rounding of
  the ratio, at most 5E-13 relative.
- Results that binary64 cannot hold keep the documented policy: zero for an
  underflow, `#NUM!` for a density overflow. Arguments above the cutoffs take
  the same path as before.

### Closed studies read pinned sources (#338)

- The replay fixtures and preparation checks of the Gamma continued-fraction,
  cache and recurrence studies read the production modules from a pinned
  commit, not from the working tree. A production change, a comment included,
  no longer needs an inverse added to those studies' tooling. One check still
  follows the working tree: the generated public Gamma block must keep the
  studied code until the study declares that production has moved on.

### Excel runner watch (#295)

- A failed Excel run is re-run once, automatically, when the failure is
  infrastructure: job set-up, checkout, or a lost runner. A failure of the
  regression or export step is never re-run automatically.
- A scheduled check opens one issue when a run sits queued with no job, or a
  job waits too long for the self-hosted runner, and closes it on recovery.
- `docs/EXCEL_VBA_CI.md` describes a hardened runner set-up: automatic logon,
  a self-restarting runner task, no standby, update hours and runner updates.

### Carried certification (#301)

- A VBA change that alters only comments and whitespace keeps the Excel
  certification and the grid bindings of the commit Excel executed, without a
  new wave. `benchmark/vba_code_identity.py` proves the code identical from
  Git and refuses on any doubt. The accuracy summary and the README assurance
  block label the evidence as carried from that commit and list the modules.
  A release is never certified on a carried binding.
### Excel suite levels (#299)

- A pull request that cannot change what Excel executes now runs a fast level
  of the Excel regression: the full suite without the two test procedures
  that drive the double-double Gamma kernel, which take almost all of its
  time. Pull requests that change VBA, the runner or an Excel policy, every
  push to a protected branch and every export still run the full suite. A
  fast run is never certification evidence.
- The runner retries a log write that another process blocks for an instant;
  one such collision failed a run whose assertions were all green.
### Studies bound to their rows (#302)

- The normal-tail study record binds the grid rows its predictions read, not
  the three grid files (preregistration Amendment 4). Promoting rows for
  another function no longer forces a metadata-only regeneration of that
  record; a change to a row it reads still makes it stale.
- A check in the Accuracy Gate fails when a study file hashes or compares a
  whole live grid without a declared reason.

### Proportionate evidence (#328)

- `CONTRIBUTING.md` and `docs/EXCEL_CERTIFICATION.md` state what evidence each
  kind of change needs: a preregistration and untouched holdout only for a new
  numerical claim; a regression test and the next batch Excel wave for a
  defect fix; reused certification for VBA changes with identical code; static
  checks and the evidence-tool suite for Python, CI and documentation. Excel
  waves certify batches of merged changes. The pull request template asks
  which row applies.
- Counts held by a record are no longer copied into `docs/*.md`; the guides
  link the record or the README assurance block. The new static check
  `restated-counts` fails on a copy, and found a stale assertion count in
  `docs/VERIFICATION_DEPTH.md`.

### Accuracy tiers (#327)

- Every accuracy contract now has a **guarantee**, which gates the release,
  and a **measured target**, the registry threshold, reported beside it. The
  guarantee is the target or a floor, whichever is looser: 1E-13 relative
  error for densities, CDFs and survivals; 1E-12 for inverses; 2E-13 for the
  balanced Beta CDF and survival. Absolute and residual metrics keep their
  thresholds. A result inside its guarantee but above its target is reported
  as "PASS · target missed" and does not block a release. No production code
  and no registry threshold changed.
- Silent wrong values, monotonicity reversals and `P + Q` mismatches fail the
  gate whatever the tier, on every row of each grid; wrong worksheet errors
  already did.
- Excel confirmed the balanced Beta guarantee at the six points where the
  route model is worst, now twelve main-grid rows: every value equals the
  model bit for bit, worst 1.38E-13 (run 43423207780, 5,987/5,987
  assertions, no other observation changed). #163 and #173 are no longer
  release blockers; meeting their targets is v1.0.2 work.

### Gamma performance study closure (#307)

- Retain the recurrence-reuse experiment, residual-preserving B4 and scalar-pair
  B5 prototypes, their measurement tools and complete available evidence. B5
  reduced warm pair cost versus B4 by 21.5–82.9% at the eight measured points;
  production functions are unchanged by this integration.
- Close the performance blocker by explicit maintainer acceptance of the
  delivered LogGamma cache and development results. Further optimization and
  ultrafast routing are deferred; eight other release blockers remain. B5 is
  not deployed in public functions, and its 3.343–28.137 ms paired timings do
  not satisfy the 100-us experimental target. Numerical contracts and frozen
  study outcomes are unchanged. See the
  [current disposition](docs/research/GAMMA_PERFORMANCE_STATUS.md).

### Public Gamma P/Q (#26)

- Regularized Gamma P and Q, and through them the Gamma, Chi-square and
  Poisson CDF, survival and inverse, use the scaled double-double kernel
  (#242). Lower Q comes from log P before rounding. The 41 public failures
  the study retained are resolved without changing a tolerance. The
  14,878-assertion suite passed in Excel (run 42529642623), and the fresh
  main and holdout exports pass 166/166 and 83/83 contracts.
- Where the double-double pair reaches its 100,000-iteration cap, the binary64
  series or continued fraction answers instead. The pair's tighter stopping
  rules would otherwise have returned `#NUM!` near `X = A` for shapes from
  about 1.07E8 to 1.9E8, and just above `X = A + 1` from about 3.3E11 to
  1.7E12, inside the `extreme_shape` domain, where the previous kernel
  answered. Found in review; `Test_PublicGamma_Reach` checks both regions
  against quadrature references. Excel run 42670065251 passed all 14,886
  assertions, and its exports changed no main or holdout observation.
- The main grid now covers the repaired path: the twelve shapes of the frozen
  `X = 2` survival ladder, from 1E-6 to 0.5, each as `Gamma_Survival(2, A, 1)`
  and the exact doubling `ChiSquare_Survival(4, 2A)`, claim `5E-15`. Before
  #26 these points were off by 3.5E-14 to 4.5E-14. Excel run 42679149964
  returned the predicted model value at all 24, worst 7.2E-17, and changed no
  other main or holdout observation.
- #26 is marked resolved in `benchmark/release_readiness.json`, so the README
  lists 9 open release blockers instead of 10.
- #24: below `X = A + 1`, Gamma Q is no longer `1 - P`. Since #242 it comes
  from log P before rounding, and #24 proves it in Excel. An untouched holdout
  of 168 rows (`benchmark/gamma_lower_q/`, 7 new shapes from 1.7E-7 to 0.465,
  the seam at `A + 1`, Gamma and Chi-square, P and Q) passes every frozen
  rule, worst survival 8.0E-17. The re-exported fitting ladder, which reached
  1.6E-9, now peaks at 8.9E-17. 22 main-grid rows cover `X = 0.5` from shape
  1E-6 to 0.1, including the issue's `Gamma_Survival(0.5, 0.0001, 1)`. Excel
  run 42702557548 passed 14,888 assertions.
- The binary64 fallback at the double-double pair's iteration cap still forms
  the complement. It runs only for shapes above about 1.07E8, where both tails
  are near 0.5, so it adds no amplification; the headers document why, and
  two assertions check it.
- #24 is marked resolved in `benchmark/release_readiness.json`: 8 open release
  blockers remain.
- #298: the Excel log records the seconds of each of the 103 test procedures
  (TIMING lines) and, after a green run, the cost per call of the Gamma kernel
  (COST lines). The instrumentation of `tests/M_STATS_PROBDIST_TEST.bas` is
  generated by `benchmark/_harness_timing.py`; studies that compare the module
  with frozen versions ignore it. Results and the retained log:
  `benchmark/harness_timing/`.
- #307 was initially registered as a v1.0.0 release blocker under the
  `performance` class. Its accepted scope and closure are documented above.
- #307: a repaired binary64 Gamma route, `PROB_TryGammaB64SeriesP` and
  `PROB_TryGammaB64ContinuedFractionQ`, was generated into the internal layer for its
  fit set (`benchmark/gamma_route_study/FIT_DESIGN.md`, #312). It has an accurate
  deviance, an exponent kept as a pair, a compensated and properly stopped lower series,
  and a continued fraction stopped at machine epsilon. Excel matched the Python model
  bit for bit at all 392 fit points and fixed the shape ceiling A2 = 10,000. The routing
  rule frozen at that ceiling was rejected by its seam preflight, and no public function
  ever called the routines. After #307 closed they left production again (about 670
  lines); `b64_route_vba.py` still reproduces them as the fit candidate `88ff6ba`
  carried them, and the fit grid is no longer registered for export.
- #300: the six study batteries that compare private ports of the #26
  arithmetic with their Python models (Precision v2, scaled product, scaled
  double-double, scaled, extended and wide Gamma; 8,901 assertions) leave the
  regression. They test no production code. `Test_STATS_PROBDIST_RunStudies`
  runs them on dispatched and export waves, against
  `.github/excel-study-policy.json`; a failure fails the job. The regression
  that every pull request runs drops to 5,987 assertions, in about 7.5 minutes
  instead of 10. The batteries took only 70 s: the rest of the time is the
  production kernel's cost (#307). The separation is generated by
  `benchmark/_harness_studies.py`, which the frozen-study comparisons strip
  first.
- An unexpected runtime error inside the new kernel propagates again, so the
  public function returns `#VALUE!` as documented. The kernel's own domain
  and cap failures (VBA error 5) still return `#NUM!` with a diagnostic.
- About 370 lines of unreachable Precision v2 code are no longer generated
  into production: a name in a comment had pulled them into the extraction.
  The remaining Precision v2 arithmetic is labelled as the production core
  it is.
- Each Gamma P/Q call now runs double-double arithmetic. Measured under #298
  in Excel 16.0, 64-bit, a call takes from about 5 ms to 170 ms, 1,000 to
  30,000 times the binary64 routine it replaced (2 to 39 microseconds). The
  Excel regression suite takes about 10 minutes, up from about 10 seconds;
  94% of that is `Test_CN_GammaSurvival`, mostly its calls to the kernel.
  Exact LogGamma reuse (#313) later cut repeated shape-100 calls to about
  10–14 ms; cold calls and large shapes remain slow (see the #307 closure
  above).
- The private-experiment entries below record the study's stages. Their
  statements that public routing is unchanged describe each stage at the
  time.

### Distribution guide

- Added calculated Standard Normal density, CDF, survival and quantile panels with shared parameters, probability areas, accessible explanations and worksheet mappings; editable SVG/PNG generation includes independent high-precision checks (#245).

- Add a reproducible SVG/PNG map of the 17 current distribution API surfaces, with mathematical supports, illustrative use cases and an accessible companion linked from the README (issue #244).

### Added

- Add a private VBA port of the bounded scaled Gamma P/Q experiment with 475 model-fidelity, monotonicity, refusal and exact-normalization assertions (#24/#26). Public kernels and prior Excel evidence are unchanged; host results and failed diagnostic attempts are recorded separately.
- Extend the private Gamma candidate to shapes through 128 and arguments through 1024, retaining the 220-point model screen and an additional subnormal counterexample. A separate shape-two product correction passes exact rational checks and all 1,772 new assertions pass in exact-source Excel execution (#24/#26). Public routing and its 41 failures remain unchanged.

- Expand the scaled Gamma development screen to 69 in-domain B6 reference points and 24 adjacent routing-boundary points, with monotonicity checks and oracle precision stability at 160/320 digits (#24/#26). Twenty out-of-domain B6 points remain explicitly excluded; public VBA acceptance is unchanged.

- Add a private scaled-arithmetic Gamma P/Q integration experiment for positive binary64 shapes up to one and arguments up to 32, including subnormal inputs (#24/#26). This revealed Python screen does not change public VBA or release acceptance.

- Add a private VBA port of the exponent-separated two-Double operations and 611 model-fidelity assertions (#24/#26), with independent rational checks and preservation of the earlier test suite. All 611 assertions pass in exact-source Excel run 42494438289 (7,715 total, 7,674 PASS, the same 41 public failures); public Gamma acceptance remains blocked.

- Extend the private Gamma arithmetic study with exponent-separated two-Double addition, subtraction, multiplication and division (#24/#26). Exact-rational regression covers cancellation, alignment and accumulated operations. This Python study is not a new public kernel or Excel-certified candidate.

- Study-only exponent-separated multiplication and subnormal rounding fixtures for the Gamma precision work (#24/#26). Exact-rational checks cover finite binary64 operand exponents and halfway cases. The generated private VBA port passes all 4,657 new arithmetic assertions in exact-source Excel run 42476278844 (7,104 total, 7,063 PASS, 41 retained public failures). Public VBA kernels and their retained failures are unchanged.
- Distribution decision guide: editable SVG, matching PNG, reproducible generator and accessible modelling assumptions for all 17 current API surfaces (#246).

- Added a numerical research index under `docs/research/`, with twenty-six annotated source records covering 2000–2026, an evaluation protocol, an issue map and an article-review template (#265). Research candidates are distinguished from validated VBA results; numerical behavior and contracts are unchanged.

- `tools/setup_repository.py` reads the GitHub Actions settings that `SETTINGS.md` documents, without writing them (#208): Actions enabled, full-SHA pinning, read-only default token permissions, no pull request approval by Actions, the outside-contributor approval policy and 90-day retention. The values live in a new `actions` block of `repository-settings.json` (schema 2). Drift is reported in the preview, `--verify` and the evidence (schema 2); an unreadable endpoint is a note, not drift.
- Project website with a searchable distribution catalogue, English/Italian Excel formula examples, installation guidance and links to current numerical evidence, using the K-repository portfolio design (#187).

- Added an unattended Excel grid export on the self-hosted runner (#181). A dispatch of **Excel VBA Regression** with `export_main`, `export_holdout` or `export_holdout_older` set (and `main_mode` full or missing-only) runs the regression and then `ci/Export-ExcelGrids.ps1` in the same job. The adapter refuses unless that run's regression record is green for the checked-out commit. It then runs the unchanged exporter modules from a workbook saved beside staged copies of the grids, under a watchdog that kills only its own Excel process on a dialog or a timeout, and checks each grid against the checkout. The artifact `excel-grid-export-<run id>` holds the grids as Excel wrote them, the environment file with the new `commit_sha` field, the regression record and log and `export-manifest.json`. `benchmark/apply_excel_export.py` applies a downloaded artifact to the exact commit: it refuses a SHA mismatch, a red regression, a missing grid or a digest mismatch, then finalizes the record, binds the manifests and validates the record against the bytes to be committed. The runner reads the repository and never writes to it. Push, pull request and plain dispatch runs are unchanged. The finalizer now refuses an environment file whose `commit_sha` is not the candidate. Three controls in `test_render_readme_assurance.py` pinned the current evidence state (the manifest commit, the #47 correction entry and the open holdout gate) and would have failed on the first export wave; they now read that state from the committed files.
- Added a release-blocking check that the Accuracy Gate's df caps match the library's (#86). `benchmark/check_df_cap_mirrors.py` reads `PROB_F_MAX_DF`, `PROB_T_MAX_DF` and `PROB_CHI_MAX_DF` from `src/M_STATS_PROBDIST_TFAMILY.bas`, converts each literal (type suffixes, exponent forms and line continuations included) to its binary64 Double, and fails unless `F_MAX_DF`, `T_MAX_DF` and `CHI_MAX_DF` in `benchmark/_contract_eval.py` are bit-identical. A missing, renamed or duplicate constant on either side, a declaration in a form it cannot verify, and a literal that is not exactly representable as a Double fail; the last avoids depending on VBA's decimal rounding, which is still unproven (#32). `test_df_cap_mirrors.py` holds the negative fixtures. Both run in `test_evidence_tools.py`, and the control is registered in `verification_depth.json`. The caps are unchanged.
- Traffic alerts now pass Issue triage and no longer fire on CI clones (#129). The alert logic moved from inline Python in the token-holding traffic job to `tools/traffic_alert.py`, run by a separate alert job of `daily-traffic.yml` with no environment and only `issues: write`. The traffic job keeps only `contents: write`. Each alert issue gets the issue form's assignee, `P3` and `repository`, the earliest open milestone, a target end date before its due date and a dependency section. Clones are still shown, but only a views spike, more stars or forks, or a new referrer raises an alert.
- Added `tests/test_release_history_scope.py` (#100). It pins that the release history policy of `tools/check_release_semantics.py`, which reports unreviewed multi-parent commits, stays disabled in this repository, so pull request merge commits pass the release check after a release tag. It also confirms that the same history is still rejected under the template profile. The merge convention in `RELEASING.md` no longer says each merge commit in a release range needs a reviewed exception.
- Added three VBA source checks to **Static checks** (#101), run on every tracked `.bas`, `.cls` and `.frm` file: component placement and `M_STATS_PROBDIST_` names equal to `VB_Name`, ASCII only, `Option Explicit`, `Option Private Module` in the core and special-function layers and never beside `K_STATS_` worksheet functions, no `Option Base`, tab or trailing white space, closed string literals and LF storage with CRLF checkout; `#If`/`#Const` blocks evaluated for VBA6 Win32, VBA7 Win32 and VBA7 Win64 with `PtrSafe` required on every `Declare` reachable under VBA7; explicit visibility on every procedure and module-level declaration, and no public name declared in two standard modules. The current source passes unchanged; positive and negative fixtures run with the Python tests.

- Added a tracked-binary check to **Static checks** (#107). A tracked file that `.gitattributes` declares binary, or that contains a NUL byte, passes only as a `.png`/`.jpg`/`.jpeg` image directly in `assets/` with a matching file signature, or through an entry in `.github/binary-allowlist.json` that records its SHA-256 and a reason. The demo workbook `examples/STATS-Distributions demo.xlsm` is allowed only by digest, so any new version fails until the allowlist is updated after review. Stale entries and NUL-containing files that `.gitattributes` treats as text also fail. `tools/README.md` describes the review and update steps.

- Added Python quality gates to **Static checks** (#105): mypy in strict mode on `tools/` and `.github/scripts/` (configured in `mypy.ini`, installed hash-locked with its full dependency closure), a probe that proves the actionlint invocation rejects a deliberately invalid workflow, and a non-required *Minimum Python (3.11)* job that runs every tool-free check and the Python tests on the documented minimum Python. Every workflow that sets up Python now uses one exact version, `3.12.16`, defined once per workflow file; the issue-triage workflow moves from 3.13.18 to it.

- Added an offline builder of the Excel workbook under test (#110, first part). `tools/devbuild/build_workbook.py` writes an `.xlsm` whose VBA project holds exactly the policy's `regression_sources`, stored as compressed source without p-code so that Excel compiles it on open, with no VBE access and no change to any tracked module. The commit is stamped under the defined name `build_commit`, a rebuild is byte-identical, and a manifest records the SHA-256 of every module and of the workbook. `tools/devbuild/verify_workbook.py` reports the binding as `VERIFIED`, `FAIL` or `UNVERIFIED`. A missing or unlisted module stops the build. Offline fixtures cover the [MS-OVBA] compression examples, the compound-file layout, the `dir` stream and the bindings. The Excel job still imports through the VBE; running the built workbook there, and its first certified run, remain open.
- Added a VBA layout check (#102, first part). `tools/format_vba.py --check` runs in **Static checks** on every tracked module: CRLF endings, no trailing white space or tab indentation, procedure, `End` and label lines in column one, exactly two blank lines after each `End` and none at the end of the file. The rules follow the modules' dominant layout; indented comment headings, continuation lines, literals and comments are untouched. 17 modules differ today only in blank lines, and the committed `tools/vba_layout_baseline.json` lists them: the check fails on any other module out of layout and on any listed module back in layout. No module is rewritten; `--write` is for the reformat that lands with an Excel evidence wave.

- Added a Markdown link check (#108). On every change, **Static checks** verifies that each relative link in every tracked Markdown file names an existing file inside the repository and that each anchor exists in its target under GitHub's heading-slug rules; links in code are ignored. A weekly, non-required *Link check* workflow requests the external links, including the wiki pages and issues, and treats rate limits and outages as warnings. No existing link was broken.
- Added a *Keep milestones issue-only* workflow (#109). Milestones belong to issues; on `pull_request_target`, a daily scan and manual runs it removes any milestone set on a pull request and lists each removal in the job summary. It checks out nothing, runs no pull-request code and holds only `pull-requests: write` (plus `issues: read`). Offline tests of its shape and script run in **Static checks**.
- Added a release workflow (#31). Pushing an annotated `vX.Y.Z` tag verifies the release: the tag must equal `VERSION` and be on `main`, release semantics must validate, the retained Excel record must validate at the tagged commit, the README assurance block must be current, and `benchmark/release_readiness.json` must declare the version certified. The workflow then builds a reproducible source bundle (modules with CRLF line endings, licence, documentation and a member manifest) with `SHA256SUMS`, attests both with GitHub build provenance, and drafts a GitHub Release with the changelog section and an asset table for the maintainer to publish. A manual run rehearses the checks and the build without attesting or releasing. The bundle builder's self-test runs in Static checks.
- Added a machine-readable repository settings baseline (#111), `docs/repo_governance/repository-settings.json`: visibility, merge methods and repository features, the five security features and the five branch and tag rulesets, with the two required checks on `main`. `tools/setup_repository.py` previews the differences, applies the baseline only with `--apply`, verifies it read-only with `--verify` (exit 1 on drift) and writes a dated JSON evidence record. Its fixtures run in Static checks against API responses recorded from this repository, without network access. A distribution review checklist with a pinned full-history Gitleaks scan, `docs/repo_governance/DISTRIBUTION.md`, is now a release step.
- Extended weekly Dependabot updates to the benchmark and lint Python requirements, with maintainer assignment and an initial priority label. mpmath 1.4 is held back: no SymPy release accepts it yet, and a change of the reference library is a deliberate evidence change, not a routine update.

- Added exact-SHA Excel certification records binding the candidate commit, imported VBA source hashes, Excel environment, regression totals, cleanup status, and retained log digest.
- Added a machine-readable verification-depth inventory of the v1.0.0 release-blocking assurance controls, with explicit live command, negative proof, and current expected evidence state.
- Added mutation controls proving that incomplete-gamma dispatch drift, Student-t coefficient corruption, stale generated contract tables, and duplicated source-threshold claims are rejected.
- Added a generated 112-function `K_STATS_*` public-API manifest and a declaration-aware drift gate that blocks accidental additions, removals, renames, module moves, or compatibility-significant signature changes.
- Bound the hard-coded module lists to the tracked files (#103). The public-API gate now derives its production modules from the `.bas` files Git tracks under `src/`, and a new release-blocking check fails when `regression_sources` in `.github/excel-evidence-policy.json` differs from the tracked `src/` and `tests/` modules or a module there is present but untracked. A new module can no longer escape the API freeze or the Excel evidence binding. Both lists and the public-API manifest are unchanged.
- Added a standardized installation and maintainer release documentation set with project-specific deployment, certification, provenance, recovery, and post-publication controls.
- Added a **Static checks** workflow for committed whitespace, procedure-scoped VBA jumps, release semantics (SemVer, `VERSION`/`CHANGELOG.md` agreement, dated releases, comparison links) and workflow validation with a version- and hash-pinned actionlint. The checkers are imported verbatim from the portfolio template into `tools/`, with their source revision and SHA-256 recorded in `tools/README.md`.
- Added Dependabot for GitHub Actions, proposing weekly reviewed pull requests that move each pinned action SHA and its version comment together.
- Added CodeQL security analysis (`security-extended`) of the Python tooling, the JavaScript workflow scripts and the GitHub Actions workflows. Pushes and a weekly schedule publish to code scanning; pull requests are analyzed read-only, without write permission. CodeQL does not analyze VBA.
- Added OpenSSF Scorecard for the default branch, published to the public Scorecard service and to code scanning.
- Added a daily, read-only label drift check that reports any difference between `.github/labels.json` and the live repository labels, using the same comparison rules as label sync but without write permission.
- Added a generated root README assurance block (#28). `benchmark/render_readme_assurance.py` renders the three evidence badges, the "Assurance at a glance" table and a new evidence-state list from one data model built from committed records: the public API manifest, the Excel regression record and policy, the contract registry, the accuracy and holdout summaries, both manifests, the coverage evaluation and a new committed `benchmark/release_readiness.json` registry of release blockers. Inputs are cross-checked; a missing, malformed or contradictory input writes nothing. Stale Excel, main-grid or holdout evidence is rendered as STALE and blocks. Incomplete export certification (#47, #29) and coverage debt (#22) stay visible and must be owned by an open blocker, and #34 and #35 cannot leave the registry without recorded evidence. The Accuracy Gate and `refresh_evidence.py` fail on any difference from a fresh render. The hand-verified figures and the hand-written evidence snapshot are replaced.
- Added a daily traffic export. GitHub keeps traffic data for 14 days only; the export appends views, clones, stars, forks, top referrers and popular paths to CSV files on the data-only `traffic-history` branch, writes the shields.io endpoints behind new README clones, visitors (14-day) and visits badges, and opens an alert issue on a traffic spike, a new star or fork, or a new referrer. Its read token lives in a dedicated `analytics` environment and the job runs no repository code; `SECURITY.md` documents the credential, its 90-day rotation and what the public branch contains.
- Added a correctness-only Python lint (Ruff, syntax errors and pyflakes rules via `ruff.toml`) to the **Static checks** workflow, installed from a hash-locked requirements file.
- Replaced the Markdown bug and feature templates with GitHub issue forms, and added a documentation form. Defect class, source identity (tag or full commit SHA), exact call, runnable example, independent reference, environment and whether the regression harness detects the defect are now required fields; all existing guidance, including bit-exact `hi;lo` arguments, boundary localisation and contract coverage, is retained.

- Added this changelog and the portfolio-standard release-history policy for
  VBA Probability Distributions.
- Added a root `VERSION` marker at `0.0.0`. This is a neutral pre-release
  baseline and does not claim that a functional release has been published.

### Changed

- The #23 study grid exists (`benchmark/gamma_series_small_shape/`): the 44-row holdout, the 3 scope probes and the 2-row counterexample of the frozen `HOLDOUT_DESIGN.md`, with references at the binary64 inputs. The design's own scope references were evaluated at the decimal inputs and differ by up to 3.2E-16 at `(1.0, 5.3)`; the generator records both readings. `Export_GammaSeriesSmallShape` fills it and echoes the inputs it parsed, the runner exports it as the study grid `gss_small_shape`, and `analyze_gamma_series_small_shape.py` scores it at 3E-15 and checks the fitting ladder's movement against `MOVEMENT_MANIFEST.md`.
- The unattended Excel export now covers the `positive_ratio_subnormal` study grids (#225). One new dispatch input, `export_studies`, names study grids, so a later study needs only an export spec, not another workflow input. It reaches the adapter through the environment and is never expanded by `cmd`, and an unknown or repeated name is refused. The five probe modules gain `Export_` entry points that write their CSV beside the workbook with no dialog, through the same private writer as the interactive `Probe_` macros, so what they compute is unchanged. A probe CSV is written whole, so the runner and `apply_excel_export.py` check it as a *generated* grid: the same header and line count, each row with the header's field count, and each row's key fields unchanged. `tests/test_excel_grid_export.py` binds the PowerShell and Python specs, the entry points and the workflow wiring, and runs the module's checks against Python's when `pwsh` is available. These tests failed on the previous code.
- The release-blocker registry now lists #163 and #173 as open silent-wrong blockers. The balanced `Beta_Survival` and `Beta_Cumulative` contracts (5E-15 and 2E-14) are exceeded: 5.45E-15 in Excel on `holdout_older`, and up to 1.4E-13 and 1.3E-13 in the binary64 route model (`benchmark/beta_balanced_survival`). #31 already counted them as release blockers; the registry did not. Neither measurement is scored by the hosted gate, so `render_readme_assurance.py` now requires both entries, as it does #34 and #35, and a test fails if either is dropped. The README assurance block is regenerated.
- One command, `python3 tools/run_static_checks.py`, now runs every static check locally and in the **Static checks** workflow (#106), replacing the workflow's per-check steps and its enforcement step. Every check runs even when an earlier one fails. The run writes one log per check, a `report.json` recording the commit, the dirty state, the pull request head, the Python version and platform, the SHA-256 of every tracked file and each check's command, status and exit code, and a Markdown summary for the job page. A check whose tool is not installed is skipped locally; `--strict`, which CI passes, fails it. The run also executes every Python unit test under `tests/`.
- The static checks, Accuracy Gate, CodeQL and Excel regression now also run on pushes and pull requests for `release/**` branches, and Dependabot targets `release/1.0.0` while that branch is active. The `Protect release branches` ruleset requires `Repository integrity (static, no Excel)` on pull requests into a release branch, and that check had no trigger there (#112).
- Argument identity for the accuracy grids now has one shared definition (#32, first part). `benchmark/_binary64.py` provides `double_key`, `as_reference_arg` and `format_double_arg`; the reference generator and the five grid tools that kept byte-identical copies of the key code now import them. Generator output (1,404 reference rows) and the reports of all five tools are byte-identical before and after. `double_key` now marks non-finite tokens such as `1e999` or `inf` as unparsable instead of keying them as infinity, because VBA `Val()` never yields them; no committed argument is affected. `test_binary64.py` proves the Python side of parser parity over 34 edge values (ordinary decimals, 17-digit round trips, the normal/subnormal boundary, subnormals, the minimum subnormal, one-ulp seams, the maximum finite Double and negatives), checks every committed main and holdout argument, and pins every tool to the shared helpers. The note on double rounding above 2^52 is corrected: Doubles there are the integers, so a `.5` token is a tie that rounds half to even. VBA `Val()` parity and the rest of #32 remain open.
- The coverage gate and the reference audit now use the shared argument identity too (#90). `check_grid_coverage.py` builds its row identity from `_grid_safety.canonical_key` and `audit_references.py` imports `canonical_key` and `double_key`, replacing their private `struct.pack` copies. Those copies disagreed with the shared key on edge rows: the audit keyed `inf` as the infinity bit pattern, and the gate read a blank regime as `all`. The gate now keys every row as the other grid tools do, then refuses a main-grid row with a non-finite or unparsable argument, a blank function or regime, or surrounding whitespace in a key field, instead of giving it an identity of its own. `-0` and `+0` stay two identities, as in `double_key`. On the committed grids the coverage verdicts and counts (2,088 rows, 1,732 main, 1,696 claimed, 36 known debt), the coverage summary and both audit reports are byte-identical before and after. `test_binary64.py` pins both tools, checks that seven key functions agree on non-finite tokens in Python and VBA spellings, a blank regime, signed zeros and subnormals, and fails if a grid script imports `struct` again.
- Clarified PR-head versus synthetic-merge validation, required post-merge release artifact rebuild/retest/hash generation, and recorded the active branch/tag protections after PR #51 review.

- **Licence changed from MIT to the Mozilla Public License 2.0 (MPL-2.0).** `LICENSE` now holds the unmodified MPL 2.0 text. MPL 2.0 is a file-level copyleft: the library can still be used in proprietary and commercial workbooks and add-ins, but distributed modifications of files from this repository must stay under MPL 2.0 with their source available. The Exhibit A notice is given once in the README licence section rather than in each VBA module, so the certified source bytes are unchanged. Earlier revisions remain available under the MIT terms they were published with. README, INSTALLATION, CONTRIBUTING and RELEASING references and badges are updated.
- Aligned the issue labels with the portfolio template. The template's 20 core labels are adopted with its exact names, colors and descriptions, adding `behavior-change`, `security`, `repository`, `question`, `duplicate`, `invalid` and `wontfix`. `CI` becomes `ci`, and `testing` is renamed `tests` in place, so it stays on existing issues and pull requests. The nine distribution-domain labels were kept at the time; `core` is recolored so that it no longer shares the template's `repository` color. The label manifest now meets the template's format rules (uppercase colors, sorted names, single-line descriptions of at most 100 characters), which the drift check enforces. Label sync supports declared renames and stops before any write if both the old and the new name exist. **Later change (2026-11-02, `529f4ba`):** the `discrete` label was removed, so 8 area labels remain and the discrete distributions have none.
- Hash-locked the existing mpmath/SymPy benchmark wheels and require binary, hash-verified installs in the Accuracy Gate.

- Moved all verification-depth proofs into the pre-gate evidence-tool shim so an intentionally red strict numerical gate cannot skip tests of the assurance machinery itself.
- Defined the product API explicitly as worksheet-facing `K_STATS_*` declarations; project-scoped `PROB_*` helpers and benchmark/test exporters remain outside the compatibility manifest.
- Standardized the pull-request review contract around exact-candidate evidence, compatibility, risk and recovery, security and provenance, and project-specific validation gates.
- `promote_grid_rows.py` now requires `--accept-reference-changes COUNT --reason` for any change to an existing reference, with COUNT matching the reviewed list exactly, and refuses to run on a grid containing any duplicate canonical key (#17).
- Pinned every GitHub Action to a full commit SHA with its release as a trailing comment, resolved from each action's own repository; each pin is the commit its floating major tag already referenced, so no executed code changed.
- Release guide steps 3 and 5 now name the concrete release-semantics command and require a green **Static checks** run on the exact candidate.
- Fixed 41 lint findings across the benchmark tooling: unused or redundant imports, unused variables (including two vestigial claim constants in the reference generator) and placeholder-free f-string prefixes. The generator's 1,404 rows are unchanged.
- `.editorconfig` now covers JavaScript workflow scripts (2-space indentation) and the Windows script types that `.gitattributes` already checks out with CRLF.
- Adopted a pull-request-only merge convention: every change, including mine, reaches `main` through a pull request. Pull requests were squash-merged until 2026-11-02 and are merged with a merge commit since then, when `Protect main` began allowing merge commits only; while `release/1.0.0` is active, task pull requests target it and reach `main` through an integration pull request (#100). Evidence changes stay in one commit, and certification binds the final merged commit. Initially policy-only, this is now backed by the required-PR and up-to-date hosted-check controls verified on 2026-09-30 and rechecked on 2026-10-29. Exact-release Excel certification remains a separate gate (#31).

- Future material changes must be staged here before release and describe
  observable behavior, compatibility, evidence, and known limitations.

### Fixed

- Make Excel evidence tooling handle mixed exports and missing certified commit objects, while retaining source/grid validation; isolate positive tooling fixtures from pending live exports (extracted from #241/#242).

- `benchmark/tchi_large_df/generate_tchi_large_df.py --merge-references` works again. The #210 seam rows that #214 appended to the grid were not produced by the generator, so the documented re-reference command refused the whole grid. The generator now takes those rows from `student_t_large_df_study/seam_study.py`, which owns them, and reports no reference change on the committed grid. `tchi_large_df/test_tchi_merge.py` runs the command in the evidence suite, and it failed before the fix.
- `tools/setup_repository.py` no longer reports paused Dependabot security updates as on (#206). GitHub pauses them when Dependabot pull requests go unanswered, and only `GET automated-security-fixes` says so. The tool now always reads that endpoint, counts the feature as on only when it is enabled and not paused, reports a pause as drift with a note on resuming it, and records `"on (paused)"` in the evidence. `--apply` fails its read-back while the feature stays paused. When the endpoint is unreadable, the record keeps the `security_and_analysis` state and says the paused state is unknown.
- `tools/setup_repository.py` refuses a private baseline that turns on private vulnerability reporting, secret scanning or push protection, which GitHub offers free only on public repositories, instead of planning writes GitHub would refuse (#207).
- The Student-t large-df contracts are adopted (#34). `StudentT_Survival` and `StudentT_Cumulative` are now held to 5E-15 relative for `df` from 1E5 to 1E8 and `|t| <= 8`, and `StudentT_InverseCumulative` to 5E-15 on the quantile for `|p - 0.5| >= 0.1` and `|q| <= 8`. Before, they were 5E-9 and 2E-10 on a narrower domain, and the inverse had no contract. `PROB_TryStudentTInvTail` now polishes its result with up to three plain Newton steps on the large-df tail, for `df >= 1E5` and a target tail of at most 0.4, so a quantile no longer stops several Doubles short of the root. Under `INVERSE_PREREGISTRATION.md`, the Excel wave at `9cbe5d9` (955/955) met every prediction: all 30 polished rows fell in their predicted outcome sets (worst 2.8E-16), 616 other Student-t, density and F rows were bit-identical, and 56 untouched holdout rows passed (worst 2.5E-16). `INVERSE_WAVE_RESULT.md` records the wave, and the #34 release blocker is resolved. The new regression `Test_TF_StudentTLargeDFQuantile` pins the five quantiles the first wave missed at 5E-16 against correctly rounded references, so the Excel evidence policy now expects 955 assertions, up from 950.
- Label synchronization no longer deletes labels that issues or pull requests still carry (#201). With `prune: true`, every live label outside `.github/labels.json` was deleted, removing it from every issue and pull request, closed ones included. Reconcile mode now checks each label it would delete against all issues and pull requests, open and closed, and stops with no change applied if one is in use, naming the labels. A name containing a comma is checked by reading every issue and pull request, at most 10,000, and the run stops on a malformed response or at the limit. The reconcile job gains `pull-requests: read`, without which the issues API omits pull requests. `tests/test_labels_sync.py` runs the real script against a local stand-in for the GitHub API.
- The label synchronization and drift summaries no longer break on a backtick, a pipe or a line break in a label name, colour, description or API message (#202). Every value is rendered as code whose delimiter the value cannot close, with line breaks turned into spaces and pipes escaped in table cells.
- The Student-t quantile repair that lets the #34 contracts be adopted is preregistered before any VBA. `benchmark/student_t_large_df_study/INVERSE_PREREGISTRATION.md` freezes up to three plain Newton steps on the large-df route after the inverse's existing loop converges, for `df >= 1E5` and a target tail of at most 0.4. Those steps remove the 3 to 6 ulps the loop's 1E-15 stopping step left. `predict_inverse.py` models it: on 72 validation points every possible outcome stays within the quantile bound (worst 0.51 of it), and it records the outcome set of each of the 30 committed rows it reaches, with every other Student-t and F row predicted bit-identical. The file also fixes a fresh seeded holdout and adopts, if the predictions hold, the three 5E-15 contracts frozen in `PRODUCTION_PREREGISTRATION.md`. `test_inverse_polish.py` keeps the model reproducible in CI. No `.bas` file, contract, grid or observation changes.
- `StudentT_Survival`, `StudentT_Cumulative` and `StudentT_InverseCumulative` are now accurate to better than 1E-15 relative for `df` from 1E5 to 1E8 and `|t| <= 8` (#34). Before, the incomplete-beta continued fraction erred by up to 4.2E-9 there, and the quantile by up to 1.8E-10. `PROB_TF_StudentTLargeDFTail` evaluates the preregistered order-5 large-df expansion statement by statement. `test_vba_large_df_source.py` binds its coefficients, arithmetic and dispatch to the preregistration. Nineteen new regressions bring the suite to 950. In the Excel wave, 58 forward rows and 44 untouched holdout rows met their predictions (worst 1.9E-16 and 7.1E-16), and every other Student-t and F row stayed bit-identical. The inverse prediction failed at 7 of 18 rows: errors of 6.9E-16 to 9.5E-16 against bounds near 6E-16, caused by the existing inverse stopping rule (`PROB_EPS = 1E-15`), not the route. Under the preregistration, no contract is tightened yet: a new preregistration will fix the stopping rule and adopt them. `benchmark/student_t_large_df_study/EXCEL_WAVE_RESULT.md` records the wave, `PRODUCTION_AMENDMENT_1.md` corrects one outside-region control tolerance taken from the model instead of Excel, and `numerical_limitations.csv` records `|t| > 8` at these df as a characterized limitation.
- The production route for the Student-t large-df tail (#34) is preregistered before any VBA, now that #72 repaired the normal kernel it needs. `benchmark/student_t_large_df_study/PRODUCTION_PREREGISTRATION.md` freezes the study's order-5 expansion for `df >= 1E5` and `|t| <= 8`: where it sits in `PROB_TryStudentTTail`, the VBA arithmetic statement by statement and the coefficients as exact literal pairs. It also fixes the predictions the Excel wave must meet (58 forward rows within 4 ulps and 2^-50, 18 inverse rows within a conditioning bound, every other Student-t, density and F row unchanged), a seeded untouched holdout and the contracts that follow if the predictions hold. `production_route_model.py` models the route on the repaired kernel; on 1670 validation points it is within 4.32E-16 of the oracle, and it is more accurate than the current continued fraction at every study fitting point where that misses 2^-50. `predict_production.py` records this in `production_predictions.json`, and `test_production_route.py` keeps it reproducible in CI. No `.bas` file, contract, grid or observation changes.
- `M_STATS_PROBDIST_ACCURACYEXPORT` now resets its four argument variables for every row. Before, an empty argument cell passed the previous row's value instead of 0, contrary to its comments. No committed row was affected, because every row supplies each argument its function uses.
- Replaced the standard normal upper-tail kernel (#72). `PROB_NormalUpperTailPositive` (a Hart rational approximation below 7.07 and a 16-level continued fraction above) was accurate in absolute terms only: up to 2.9E-9 relative error below 7.07, and up to 5.7E-14 in the far tail because it rounded `z²` before the exponential. The new `PROB_NormalUpperTail` in `M_STATS_PROBDIST_SPECIALFUNCS` implements the validated design of `benchmark/normal_tail_study`: a degree-(7, 7) rational on `[0, 3)`, a 60-level continued fraction above, and the split exponential `PROB_ExpNegHalfSquare` in `M_STATS_PROBDIST_CORE`, which `PROB_NormalPDF` also uses now. In the binary64 model its worst relative error is 5.5E-16. It feeds the Normal, Lognormal and Standard Normal cumulative, survival and interval functions, `NormalStandard_Density`, and the Halley step of the normal inverses; `Normal_Density` and `Lognormal_Density` are unchanged. New regression sections `Test_Core_ExpNegHalfSquare` and `Test_NF_TailRelativeAccuracy` pin 21 points at 2E-15 relative. `test_vba_kernel_source.py` checks that every VBA constant, the order of the arithmetic, the wiring and every new test reference match the validated model. The public API is unchanged. The main and holdout grids were then re-exported against this source, as recorded below.
  - With the repaired kernel measured in Excel, the survival contracts are widened as far as the evidence supports. `NormalStandard_Survival` becomes 5E-15 for |Z| <= 6, instead of 2E-14 for |Z| <= 3.25; Excel measures at most 2.56E-16 over 23 points. `Normal_Survival` keeps 5E-15, now for |z| <= 4, where the first-order bound including the rounding of the standardized argument stays below it (4.64E-15). `Lognormal_Survival` keeps 5E-15, now for |z| <= 3.5, the range Excel measured (at most 1.9E-16); its domain notes that a large |MeanLog|/StdDevLog adds rounding independent of the kernel. `SurvivalTailRel` in `numerical_limitations.csv` is resolved, with its old figures kept as history. `survival_boundary_summary.md` records the re-export.
  - The 73 survival references held as debt under #159 are re-based in the same wave, from the source that owns each row: the `beta_f_unbalanced` and `cdf_large_shape` study grids for the main-grid copies, `generate_reference_values.py` (which now evaluates the 1.96 normal survival rows and the tiny_unbalanced F survival rows at the Double the exporter passes), `holdout/generate_holdout.py`, and the `holdout_older` and `survival_boundary` generators. `benchmark/rebase_survival_debt.py` requires one source row per cell and agreement with the independent oracle to the 25-digit floor, changes only the reference cell, and records every old and new value in `study_reference_rebase.csv`. `check_survival_references.py` now finds 948 of 948 references at the floor and an empty debt registry. No observation changed for this; the main grid and the holdout were re-exported to rebind them.
  - The Excel evidence policy now expects 931 assertions, the 909 before plus the 22 of `Test_Core_ExpNegHalfSquare` and `Test_NF_TailRelativeAccuracy`.
  - Finding F1 of `benchmark/student_t_large_df_study` measured the kernel this replaces, so it stays bound to that kernel: a verbatim copy of `src/M_STATS_PROBDIST_NORMALFAMILY.bas` at `495d0cf` and the 12 Excel observations of that kernel, both under `f1_frozen/`. `source_binding.json` records their origin, and `model_fidelity.origin_problems` checks it, rebuilding both copies from that commit where the clone has it. Amendment 2 of `PRODUCTION_FEASIBILITY.md` records the change; F1's conclusions are unchanged.
  - `benchmark/beta_balanced_survival/results.json` is re-measured because the comment corrections changed the text of six procedures it binds. Only their binding hashes changed; every measured value is identical.
- The three `LogGamma` rows of `benchmark/holdout_older` are scored again, by `LogGamma.general.output_rel` (#171). `1fac483` retired `LogGamma.all.output`, and since then no contract had the rows' `all` label. Their arguments, 0.65, 3.7 and 12.3, are in the `general` domain, so I changed their three `regime` cells to `general`, the main grid's label; no argument, reference or observation changed. The observations still represent today's `PROB_LogGamma`: since the 2026-07-21 export, the only change to it added the Z <= 0.25 branch, and a binary64 replay of the Lanczos branch reproduces these three observations and all 27 main-grid ones bit for bit. Measured against references recomputed at 70 digits by two routes, the worst error is 1.30E-14 relative against the 5E-13 threshold. The summary now records 60 PASS and 3 FAIL across 63 contracts and no unscored row. `check_holdout_older_summary.py` now also fails when a row is neither scored nor covered by a `characterization_only` contract, and `test_analyze_holdout_older.py` proves it. The grid's SHA-256 is bound by `benchmark/normal_tail_study/results.json`, which is regenerated with no recorded value changed.
- `benchmark/holdout_older/holdout_older_summary.md` now matches a re-run of its analyzer, and a check fails when it does not (#164). The committed summary dated from `ecf3e45` (2026-07-21) and still reported 63 PASS after `43d2415` retightened `Gamma_Cumulative.all.output` and `Gamma_Survival.all.output`, `1fac483` retired `LogGamma.all.output` and #159 re-based the references. The regenerated summary records 59 PASS and 3 FAIL across 62 contracts. The three are `Gamma_Cumulative.all.output` (1.45E-14 against 3E-15), `Gamma_Survival.all.output` (2.16E-14 against 5E-15) and `Beta_Survival.balanced.output_rel` (5.45E-15 against 5E-15, tracked in #163). The analyzer now lists every failing row with its arguments and contract, and every row no contract scores. The new `holdout_older/check_holdout_older_summary.py` re-renders the summary and fails when the committed file differs; `holdout_older/test_analyze_holdout_older.py` proves that a tightened or retired contract, a hand-edited verdict and a missing file fail it. Both run in `benchmark/test_evidence_tools.py` (49 commands, up from 47), and the check is registered as the `older-holdout-summary-currency` release-blocking control. A bare `refresh_evidence.py` now regenerates the summary. No grid, reference, observation, contract or threshold changed. `benchmark/holdout_older/README.md` records the per-row evidence: the Gamma observations predate the 2026-07-29, 2026-08-06 and 2026-08-27 incomplete-gamma source changes and have not been re-exported since.
- The large-shape CDF generator no longer accepts a value from a series or continued fraction that reached its iteration cap (#167). It certified each reference by agreement between two precisions, but at A = X = 1E12 the Gamma series stops at 3,000,000 terms and both precisions return the same truncated sum (0.49865 instead of 0.5000001). Each routine now raises `NotConverged` at its cap, and the generator drops that point. The committed grid never contained such a point, and its references are unchanged. `cdf_large_shape/test_generate_cdf_large_shape.py` covers the caps and the reported case.
- Survival references are now evaluated at the binary64 argument and checked against a direct upper tail (#159). 395 committed survival references agreed with a direct recomputation to fewer than the 25 digits the reference audits require. Three generator causes are fixed: references taken at the decimal token or the unrounded design value instead of the Double the exporter passes; a fixed 30-digit precision in `cdf_large_shape`; and `1 - CDF` at 53 bits in `tchi_large_df`, whose Chi-square rows also move from the Wilson-Hilferty limit to Temme's uniform expansion. The `envelope_domain` probability rows and `survival_boundary` now have committed generators. Every study generator gained `--merge-references`, which changes reference cells only and records each change in `benchmark/study_reference_rebase.csv`; with it, `beta_f_unbalanced`, `cdf_large_shape`, the three `f_envelope` sweeps, `tchi_large_df`, `holdout_older` and `excel_comparison` were re-referenced without touching an observation. The new release-blocking check `benchmark/check_survival_references.py` recomputes all 948 survival references at their binary64 arguments and fails below the floor, with negative fixtures in `test_survival_references.py`. 73 references stay registered as debt in `benchmark/survival_reference_debt.json` and are re-based with the #81 wave: 49 in the main grid and 15 in the holdout, whose manifest bindings block the change until a fresh Excel export, and 9 that the #72 normal-tail record reads, re-based when that kernel evidence is redone. The main generator does not yet emit the main-grid copies of the `beta_f_unbalanced` and `cdf_large_shape` rows; that gap must be closed in the same wave. The strict gate and the independent-holdout verdicts are unchanged, and the normal-tail record was regenerated and records the same values. One study verdict moves: on `holdout_older`, the corrected reference raises the measured `Beta_Survival` error at (0.82, 2.7, 3.4) from 4.34E-15 to 5.45E-15, above the 5E-15 `Beta_Survival.balanced.output_rel` threshold. The corrected references reveal that breach; #163 tracks it, and #164 owns the stale `holdout_older_summary.md`, which this change does not regenerate. `benchmark/cross_check_scipy.md` was regenerated for the re-referenced `beta_f_unbalanced` grid: the same 655 rows are confirmed, and SciPy's worst difference on Beta survival falls from 1.3E-12 to 5.9E-15.
- `benchmark/cross_check_scipy.py` no longer counts functions it has no SciPy mapping for as beyond SciPy's range (#154). On the grids at `release/1.0.0` commit `c9b1819` it reported 321 confirmed and 316 "beyond range", and silently dropped 38 rows with an empty argument. 308 of the 316 were Binomial, Poisson and other functions it never compared. Every row is now in exactly one class: confirmed, beyond SciPy's range with the reason, or not mapped with the function's row count and reason. I added exact SciPy mappings for every Binomial, Poisson, Geometric, Negative Binomial, Hypergeometric and Discrete Uniform function in the grids, the chi-square and F densities, and the normal and lognormal inverses. The parameterisation is stated in the script: Geometric counts failures, so it maps to `geom` with `loc=-1`; Negative Binomial counts failures, like `nbinom`; Hypergeometric takes (k, sample size, population successes, population size); the discrete uniform's upper bound is inclusive, SciPy's is not. `Normal_IntervalProbability` and `Lognormal_ParametersFromMeanStdDev` stay unmapped because SciPy has no exact equivalent. The tolerance logic is unchanged. The committed `cross_check_scipy.md` is regenerated from the three grids at `c9b1819`, with their SHA-256 and the SciPy 1.17.1, NumPy 2.4.6 and mpmath 1.3.0 versions: of 675 rows, 655 are confirmed (worst relative difference 2.3E-10, `Binomial_LogPMF` at n = 5E6), 8 are beyond range (the same `F_Cumulative`/`F_Survival` points at df2 = 1E8 and 1E10) and 12 are not mapped. The largest relative differences of the new mappings are `Binomial_LogPMF` 2.3E-10, `Poisson_PMF` 1.6E-10, `Poisson_LogPMF` 1.9E-11 and `Hypergeometric_LogPMF` 1.5E-11; every other new mapping agrees within 3E-13. No reference or grid changed. On the grids of `0e1cfe7` the new script reproduces the previous record's 242 confirmed and 8 beyond, function by function. The "Reference integrity" section of `benchmark/README.md` states this coverage. The new `benchmark/test_cross_check_scipy.py` shows on a fixture that an unmapped function is reported as not mapped, never as beyond range, even with shape parameters above the limit; with SciPy installed it checks every mapping against hand-computed and mpmath values, chosen so a wrong convention fails. CI has no SciPy, so there it runs the fixture and skips the known-value part.
- `benchmark/generate_reference_values.py` no longer contains a `Lognormal_ParametersFromMeanStdDev` loop that computed reference values and emitted no row (#89). The 10 committed rows for that function come from the `density_helpers` evidence set, so I removed the loop and its now-unused `_lognorm_params` helper instead of generating duplicates of those rows. The generator's reference rows and report are byte-identical before and after, and no committed grid or manifest changed. `benchmark/test_grid_regeneration.py` now fails if any `for` loop in a `build_*` generator function computes values without emitting a row, and pins the committed rows to the 10 `density_helpers` rows; it detects the removed loop.
- `benchmark/refresh_evidence.py --check` no longer rewrites the tracked `benchmark/accuracy_summary.md` (#88). Its strict gate step ran `compute_errors.py` with the default `--out`, so a run documented as "verify only, change nothing" could leave a modified evidence file. Every verify step now writes its output to a temporary directory, as the hosted Accuracy Gate writes its strict run to `${RUNNER_TEMP}`: `compute_errors.py` and `analyze_holdout.py`, which gains an `--out` option, get temporary paths. The save-and-restore of `holdout_summary.md` is removed. `--check` also compares the Git working tree before and after verification and fails on any change. The default refresh mode still writes both committed summaries. `benchmark/test_refresh_evidence.py` runs both modes in a clean clone with stale committed summaries: `--check` must leave `git status` and every tracked file unchanged, a verify step that writes a tracked file must fail `--check`, and the default mode must regenerate both summaries. The first case fails on the previous code.
- The daily traffic export works again with a GitHub App instead of a personal access token (#142). The 2026-11-04 run failed because `TRAFFIC_TOKEN` is no longer configured. The traffic job now mints an installation token with `actions/create-github-app-token` (pinned to v3.3.0's commit), scoped to this repository with `administration: read` only and revoked when the job ends, from `TRAFFIC_APP_CLIENT_ID` and `TRAFFIC_APP_PRIVATE_KEY` in the `analytics` environment. `SECURITY.md` describes the app credential and when to rotate its key.
- The normal-tail study's validator now measures ULP distances across zero correctly (#148). `ulps_apart` in `benchmark/normal_tail_study/validate_kernel.py` mapped −0.0 to a huge negative integer, so (−0.0, 5E-324) measured about 2^63 steps instead of 1. It now uses the ordered-integer image of each Double: +0 and −0 are one point, and subnormals, the sign change and binade boundaries are ordinary steps. NaN raises an error instead of returning a distance. The validator keeps its own copy, so `results.json` does not depend on an unbound file; the new `test_ulps_apart.py` checks the edge cases and that the copy agrees with the Student-t study's `model_fidelity.ulp_distance` on every pair of edge values and on 20 000 seeded random pairs. No recorded pair is zero or crosses zero, so no study value changed: the record was regenerated with that reason, only the validator's digest, the timestamps and the runtime changed, `--verify` reports VERIFIED with status PASS, and the holdout was not evaluated (`holdout_exposure` and A6 are unchanged).
- The normal-tail study's `holdout_record.py` creates its lock file and its temporary output file with owner-only permissions (`0o600`) instead of world-readable `0o644` (#137, CodeQL alerts 11 and 12). A test checks both modes on POSIX.
- The release workflow now requires Excel certification of the exact tagged commit (#76). It validated only the retained record without `--candidate-sha`, so a later tag with identical VBA bytes, such as a documentation-only commit, could pass on an earlier commit's Excel run. The workflow now takes the checked-out `HEAD^{commit}` as the candidate, requires it to equal the tag's peeled commit, and uses it for every check, the build and the attestation. The new `.github/scripts/certify_release_candidate.py` finds a green Excel VBA Regression run of that commit and validates its artifact with `--candidate-sha` and `--evidence-ref` set to the commit, `--require-pass` and the retained log; the record must name that run. A tag push stops without one, and the attestation and draft jobs also require it. A rehearsal checks the dispatched ref's commit the same way and reports UNCERTIFIED as a warning in its summary; it never attests or releases. The retained record is still validated at the candidate and is unchanged. `tests/test_certify_release_candidate.py` covers the matching commit, a later commit with identical numerical source bytes, and runs that did not execute the commit. `RELEASING.md` and `docs/EXCEL_CERTIFICATION.md` describe the binding and how to produce the run before tagging.

- The #72 normal-tail study now enforces its one-shot holdout rule (#80). Before, every run of `benchmark/normal_tail_study/validate_kernel.py` evaluated the holdout again and rewrote `evaluated_once: true`, so a repeat could be neither prevented nor detected. `results.json` now carries a `holdout_exposure` record: status `EVALUATED`, one exposure, the SHA-256 of the coefficient file, the frozen preregistration text and the seeded holdout points, and the SHA-256 of the A6 block. It was added after the last recorded value, with every recorded measurement, including the original A6, byte-for-byte unchanged. The validator needs an explicit mode. `--verify` is a read-only replay of everything except the holdout, and reports the recorded A6 as retained, not re-measured. `--regenerate --reason` rewrites everything except the holdout and keeps the exposure record and A6. `--first-evaluation` is refused once an exposure is recorded. Every mode refuses a missing, malformed, inconsistent or re-bound record instead of resetting it. Writes are atomic, and an interrupted first evaluation leaves the holdout recorded as exposed. Every writing mode holds an exclusive lock file from before it reads the record until it exits, so two concurrent first evaluations evaluate the holdout once; a lock left by a killed run blocks every mode until it is removed by hand, and removing it never reopens an exposed holdout. The recorded PASS is retained, and the holdout was not evaluated to make this change. Synthetic fixtures (`test_holdout_record.py`) and the pinned A6 digest in `test_kernel_model.py` run in CI. #78 and #79 remain open.
- The #72 normal-tail study's P2 Excel-wave bounds now follow a stated and derived conditioning rule (#78). As frozen, the survival condition number `z·φ/Q` was negative for negative `z`, so the bound fell below `2^-50`, and the Lognormal argument error was 0/0 at `x = 1, μ = 0`. The validator had silently used `|z|` and dropped the zero-denominator term. Amendment 2, appended to `benchmark/normal_tail_study/PREREGISTRATION.md` with the frozen text byte-for-byte unchanged, states `κ = |z|·φ/F` for survival and cumulative alike, and writes the standardisation term as `φ(z)·η/F` with `η` the derived absolute error of the computed `z`. That is the frozen `κ·δ` wherever `δ` is defined, and it gives exactly `2^-50` at the centre. It discloses that it was written after the holdout had been evaluated (2026-10-13) and the predictions recorded. Nothing was refitted, no threshold changed, and the holdout was not evaluated: `results.json` was regenerated with the exposure record and A6 carried over. Every predicted value, error and outcome is unchanged, and one bound moved by one ulp. A new CI fixture, `test_conditioning.py`, covers negative-`z`, exact-centre, near-centre and seam rows. #78 stays open for the issue and review-thread updates.
- The #72 normal-tail study now fails closed on an unverified fit convergence and on stale results (#79). The preregistration made a nonconvergent fit a study failure but defined no criterion, and `derive_kernel.py` kept the best of 120 Lawson iterations without a decision. Amendment 3, appended to `benchmark/normal_tail_study/PREREGISTRATION.md` with the frozen text and Amendments 1–2 byte-for-byte unchanged, defines one: the selected iterate must alternate at 16 points and be levelled within 1% of the de la Vallée Poussin lower bound on the best node maximum; otherwise the fit is `CAP_EXHAUSTED` (still falling at the frozen cap) or `NOT_CONVERGED`, and the study fails. It discloses that the fit and the holdout had been observed, and that the 1% tolerance was chosen after seeing the fit's 3.34E-3. `derive_kernel.py` records the per-iteration evidence in `fit_convergence.json` and refuses to write or accept coefficients for a capped, unconverged or missing-status fit. Re-running the frozen fit reproduced `kernel_coefficients.json` byte for byte: CONVERGED, levelled within 1% from iterate 53. `results.json` now also binds the SHA-256 of the generator, models, validator, preregistration and inputs. A CI fixture rejects any change to them until `validate_kernel.py --regenerate --reason` rewrites the record, and `--verify` reports such a record as STALE. The record was regenerated without evaluating the holdout. The exposure record and A6 are unchanged, every other recorded value is unchanged, and the status stays PASS. New fixtures, `test_fit_convergence.py` and `test_result_binding.py`, cover deliberate capped, nonconvergent and missing-status fits and mutations of every bound file. #79 stays open for the issue and review-thread updates.
- The retained Excel certification record now validates against the committed main grid (#47). Excel exports CSV with CRLF line endings and Git stores grids as LF, so the record's grid digest never matched the committed bytes. An exported grid entry now carries two exact digests: `sha256` of the committed LF bytes and `raw_sha256` of the bytes Excel wrote. The validator requires the first to equal the committed blob and the second to equal an exact line-ending form of it. The finalizer records both and refuses grids Git would not store as LF. The retained record was reconciled from its own evidence, with a `corrections` entry the validator restricts to re-expressing a recorded digest; no run, export or observation was added. The Accuracy Gate and `refresh_evidence.py` now validate the retained record itself on every change, and the README shows the main-grid export as certified. The dated evidence-snapshot paragraphs in five documents are replaced by a pointer to the generated README block.
- Clarified that the MPL exemption for independently written files does not
  extend to new files containing copied or adapted MPL-covered code (#63).

- Evidence refresh checks its Git prerequisite before any writes and reports
  an actionable error when Git cannot run. Git on PATH and full local history
  are now explicit evidence-tool prerequisites, including for Desktop users.

- README assurance rendering now validates the retained Excel candidate and
  exact source blobs with the canonical certification validator, and rejects
  all-PASS records without an observed Excel version, build or Office bitness.
  Negative fixtures cover both review findings from #60; local Git history is
  required, with no network access during rendering.

- Fixed `generate_reference_values.py` overwriting the committed grid by default. Run as previously documented, it replaced the 2,088-row `probability_accuracy_grid.csv` with 1,404 generator rows, deleting 706 rows and blanking every Excel observation. It is now report-only by default; `--out` writes reference rows only to a non-authoritative file and refuses the committed main or holdout grid and any file that already carries observations (#17).
- Fixed the `migrate_references.py` write check, which compared only the number of filled observations and so could not detect one observation replaced by another. It now asserts every observation value, row key and row order (#17).

### Documentation

- The README gains a "Why pure VBA" section. It explains why a dependency-free library matters where IT policy blocks add-ins, Python and R, and shows where the numerical work goes through three repaired defects with their evidence: the normal upper tail (#72), Student t at large degrees of freedom (#34) and small-shape Gamma (#23). It also gives the trade-offs plainly: interpreted performance, accuracy claimed only in tested domains, the VBA tooling, and a narrow audience.
- `docs/repo_governance/ISSUE_LABELS.md` now has the label catalogue with colours, usage tables for priorities, types, status and the 8 repository-specific area labels, and a closing-issues section (#203). `tests/test_issue_labels.py` fails when the guide drifts from `.github/labels.json`, or when the issue forms and Dependabot name different assignees. The label-management changes adapt the template solution recorded in `tools/README.md`.
- Reconciled stale study statuses and unsupported claims in committed outputs and printed messages (#87). `chisq_reference.json` kept the `PROVISIONAL - INCOMPLETE` status it was generated with on 2026-08-29, after every leg had run. Those fields are unchanged; a dated `status_amendments` entry after them records the checkpoint as complete and cites `chisq_crosscheck.json`, its leg records (Rmpfr at df 1E6 and 1E7 only) and the plan's decision. No other byte changed. `chisq_reference.py` no longer writes or prints a checkpoint status. `cross_check_scipy.md` no longer says its 8 points beyond SciPy's range are covered by 50-vs-80-digit self-consistency, which no committed tool records. It now states that they are not independently confirmed and lists its three input grids with their SHA-256. It was regenerated from the grids it was first run on (commit `0e1cfe7`), so every count and difference is unchanged, and two runs are byte-identical. The LogGamma1p analyzer no longer cites the retired 6.1E-14 `PROB_LogGamma` claim as a contract. The large-shape density analyzer no longer calls the gap between the exported kernel and its own Loader-in-Double the CR-P1-01 defect. The large-shape CDF generator no longer calls its self-checks independent routes. No reference value, observation or contract changed.
- Recorded a model-study PASS for #72 under Amendment 1 (`benchmark/normal_tail_study/PREREGISTRATION.md`), disclosed as written after the first run reported failure of A2 only. A2′ replaces strict positivity with a Horner cancellation-factor bound of 1 + 2^-20; the recorded factor is 1 + 1.5E-7. The coefficients were not refitted. The retained record reports one holdout evaluation on 15,000 points: worst relative error 5.5E-16 for Q, 3.9E-16 for 1 − Q and 3.3E-16 for the density, all within 2^-50. **Audit qualification (2026-10-29):** #78–#80 still require conditioning-rule reconciliation, fit-convergence/result-provenance controls and enforcement of the one-shot holdout record. Those gaps do not establish that a repeat evaluation occurred or that the coefficients are wrong, but the recorded PASS does not complete study acceptance or establish readiness for release. Production implementation remains proposed in draft #81; exact-source Excel validation remains outstanding under #72.
- Recorded the first preregistered derivation of the #72 normal-tail kernel (`benchmark/normal_tail_study/`), before Amendment 1. That run reported failure of A2: the fitted numerator's `z^7` coefficient is −2.54E-10, contrary to the all-positive requirement. Its recorded cancellation-factor increase on `[0, 3]` is 1.5E-7, a bounded effect rather than no effect. The other reported checks passed; the recorded worst relative error was 5.3E-16 against 2.9E-9 for the existing-kernel model, and the #34 route reached 3.7E-16. The holdout was not evaluated in that first run. Per-row Excel-wave predictions were recorded for 159 Normal, Lognormal and Standard Normal rows. Amendment 1 later resolved the A2 design decision, while the evidence-control qualifications above remain open.
- Preregistered the normal upper-tail kernel repair (#72) before any coefficient is derived: `benchmark/normal_tail_study/PREREGISTRATION.md`. The current `PROB_NormalUpperTailPositive` is accurate in absolute terms only: up to 2.9E-9 relative error below its 7.07 split, and up to 5.7E-14 in the far tail because it rounds `z²` before the exponential (as does `PROB_NormalPDF`). The design is a degree-(7, 7) rational on `[0, 3)`, a 60-level continued fraction above, an exponential factor split so that its main argument is exact, and constants built from 15-digit literal pairs. Its acceptance bound is `2^-50` relative on fresh validation and holdout sets, and on the #34 route. It discloses the scratch exploration that chose the design, and freezes falsifiable predictions for every affected Normal, Lognormal and Standard Normal row in the next Excel wave. #72 is registered as an open release blocker.
- Recorded finding F1 for #34 before any VBA change (`benchmark/student_t_large_df_study/PRODUCTION_FEASIBILITY.md`). The binary64 model meets 2^-50 at every fitting point with an exact normal tail, but reports error up to 5.3E-10 at t = 6 with its copy of the existing VBA normal-tail kernel. That route is worse than the current observations at 7 of 36 fitting points, against the preregistered improvement rule. The fixture reports agreement with 12 committed Excel normal-tail observations, 9 exactly. **Audit qualification (2026-10-29):** its original "within 2 ulps" claim uses relative-epsilon units rather than true ULP spacing, and the copied model lacks production-source binding; #77 owns both corrections. #72 now owns the selected normal-tail repair, with draft #81 proposing its implementation. F1 remains qualified model evidence, not validated Student-t production behavior.
- `INSTALLATION.md` now explains that a GitHub source archive omits `.github/`, `.gitattributes`, `.gitignore`, `.editorconfig` and Git history, so maintainer validation needs a `git clone`.
- Reconciled release-readiness, provenance and certification instructions with the current evidence; corrected comparison totals, qualified numerical claims, and repaired the disabled Discussions navigation.

### Validation

- The #23 post-fix Excel wave (run 42365758589, 955/955) passed the frozen design. The 44-row holdout's worst error is 2.32E-15 and the scope probes' is 5.7E-16, both under 3E-15, with the Gamma and Chi-square routes bit-identical. The fitting ladder's fixed CDF rows reach 2.04E-15, down from 1.28E-14. One frozen movement prediction was falsified: the `X = 2` continued-fraction survival moved, because that path shares the corrected prefactor. The analyzer records it as falsified and checks its explanation: only off-grid shapes moved, the CDF did not, and every moved error shrank, to 4.53E-14 at worst, which still breaches 5E-15 (#26). Promotion into the main grid and the #13 rerun remain (`benchmark/gamma_series_small_shape/WAVE_RESULT.md`).
- The independent holdout grid now has a certified Excel export, and the #29 release blocker is resolved. In #182, Excel VBA Regression run 42200065180 exported the main and holdout grids unattended at `f1dc6f6`, in the same job as the 909/909 regression, and one evidence commit bound both. `excel_regression_record.json` certifies `benchmark/holdout/holdout_grid.csv`, and the Accuracy Gate validates it with `check_excel_certification.py --require-pass --require-grid`.
- Added negative controls for Excel candidate/source/workflow SHA drift, assertion-count drift, cleanup failure, and false grid export target/hash/row-count claims.
- Added fail-closed meta-validation that rejects missing controls, missing proof scripts, unsupported states, or negative proofs not wired into the hosted pre-gate shim.
- Registered `committed-whitespace`, `vba-procedure-jumps` and `release-semantics` as release-blocking controls, each proved by its own self-test fixtures before the strict accuracy gate.
- Added the `ci-test-coverage` release-blocking control (#104). `tools/check_ci_test_coverage.py` fails when a tracked `test_*.py` file is run by no pull-request workflow step and no runner list. It is deliberately conservative: it credits only a few recognized step shapes and reports anything else. Unrecognized shapes include path-filtered workflows, unrecognized conditions, `continue-on-error` steps, and steps containing command lists, pipelines, substitutions or early exits. A test that runs only with full proofs passes only when changing it alone selects full proofs. The Accuracy Gate's selection job now runs every `tests/` module and this check on every event. Before, `tests/test_check_issues.py` ran only in the path-filtered Issue triage workflow.
- Added the `grid-regeneration-safety` release-blocking control. `check_grid_keys.py` rejects duplicate canonical keys and non-canonical schemas in the committed main and holdout grids; `test_grid_regeneration.py` proves the generator, promotion and migration safeguards against temporary grids, plus one real default generator run verified to leave the committed grid byte-identical (#17).
- Added negative controls proving that parameter type/order, `ByVal`/`ByRef`, `Optional` defaults, return types, additive API, renames, and module moves are detected while implementation-only edits do not create API drift.
- Corrected the fidelity metric of the #34 finding F1 and bound its model to the VBA source (#77). The fixture now measures true binary64 ULP distance, the ordered-integer distance between bit patterns, instead of relative error in units of machine epsilon, which let a three-step mismatch pass the two-ULP limit. Re-measured, 9 of the 12 committed normal observations match exactly and the other 3 are 1, 1 and 2 ULPs apart (first recorded as "within 1.25 ulps"); the limit is unchanged and holds. `source_binding.json` records the SHA-256 of the four VBA normal-kernel procedures, five constants and the model. `model_fidelity.py` inventories all 55 executable statements of those procedures: 51 are translated to Python and compared by syntax tree with the model, keeping operators, signs, literals, loop bounds, branches and order. The other 4, the density's underflow guard, are listed as intentionally unchecked, with the guard constant required to stay above the modelled domain. A statement in neither group, or any difference, fails the F1 fixture, and `--record` refuses to re-record. `test_model_fidelity.py` proves the metric's edge cases and the three-step negative. It also proves mutations of a Hart coefficient and sign, the split, the continued-fraction depth and initializer, a loop bound, a predicate, the density and its guard, and a statement in neither group. F1's conclusions are unchanged; `PRODUCTION_FEASIBILITY.md` Amendment 1 records the correction and withdraws the unverified attribution of the differences to VBA `Exp`.
- Measured the balanced `Beta_Survival` route against binary64-argument references (#163, which stays open). `benchmark/beta_balanced_survival/` holds a statement-by-statement binary64 model of the Beta CDF and survival route, its constants read from `src/` and its procedures bound by hash. The model evaluates with the x87 extended intermediates VBA uses, which reproduce all 57 committed `PROB_LogGamma` observations where plain binary64 reproduces 11, and it reproduces all 368 committed Excel observations it evaluates bit for bit. The `Beta_Survival(0.82, 2.7, 3.4)` error of 5.45E-15 is typical, not isolated: 13 of its 16 binary64 neighbours and 108 of 650 nearby points exceed the 5E-15 threshold, and across 1911 balanced points with shapes from 0.5 to 19 the worst is 6.70E-14, reaching 1.38E-13 at shapes up to 100. The cause is the prefactor's normalization `PROB_LogBeta`: `PROB_LogGamma`'s Lanczos coefficients are truncated to 15 digits (`PROB_LANCZOS_P2` by 2.7E-12), and the literal prefactor rounds terms of the size of LogGamma(a + b). It is not a complement and not the continued fraction. No variant evaluated, including an exact `PROB_LogBeta`, full-precision coefficients and the Loader prefactor, meets 5E-15 across the domain. The study records that the evidence supports recalibrating the contract and states the threshold the measurement supports; it changes no source, grid, observation, reference, contract or threshold. `test_beta_route_model.py` runs in `test_evidence_tools.py`.
- Verified the changelog structure, policy links, section ordering, and
  repository-specific versioning scope.

### Known limitations

- The Student-t survival and cumulative are not monotone across the large-df seams (#210). The continued fraction outside each seam errs by more than the true change across one Double: up to 3.2E-12 relative across df = 1E5 and 8.1E-11 across |t| = 8 at df = 1E7, measured in Excel on 130 seam rows (`benchmark/student_t_large_df_study/SEAM_STUDY.md`). Complement and symmetry hold at every seam point. The same study found the Student-t inverse 1.3E-12 off at df = 1E7 near q = -8, inside its new 5E-15 contract; #213 tracks it as an open release blocker.
- Exact-SHA Excel certification tooling (#38) is merged and inventoried. **Status reconciled 2026-11-07:** the retained Excel record certifies `9cbe5d9da74847be506373d5075b6ee880ed6e20` (regression 955/955) with the main and holdout grids bound. That is a historical candidate, not certification of the exact release tag, which the release workflow requires separately (#31). #29, #47, #76, #77, #78, #79 and #80 are closed. The remaining release blockers are those still open in `benchmark/release_readiness.json`. A green Accuracy Gate alone does not certify a release.
- Earlier project history has not been reconstructed. Existing commits, tags,
  releases, and repository documentation remain the authoritative record for
  changes made before this changelog was introduced.

---

[Unreleased]: https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/compare/v1.0.1...HEAD
[1.0.1]: https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/compare/v1.0.0...v1.0.1
[1.0.0]: https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/tag/v1.0.0
