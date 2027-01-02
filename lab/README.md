# Probability Lab — development preview

Issue [#520](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/520) (v1.2.0). A development preview of the Lab is published on GitHub Pages and included in the v1.0.1 source; its completion is scheduled for v1.2.0.

## Run locally

From the repository root, serve the repository with any static HTTP server, for example:

```sh
python -m http.server 8000 --bind 127.0.0.1
```

Open `http://127.0.0.1:8000/lab/` in a browser. All calculation, rendering and formula generation use local JavaScript, with no external runtime dependencies or data requests.

## Architecture

- `index.html`: responsive workspace and semantic page structure.
- `lab.css`: isolated navy/white/gold visual system, with a dark theme that follows the operating-system preference.
- `tests/a11y.cjs`: accessibility checks used by the browser smoke test. It runs axe-core 4.14.1, pinned by the lockfile and loaded locally, and measures contrast in both themes. It also checks that Tab reaches every control, that focus is visible and that there is no keyboard trap. See [ACCESSIBILITY.md](ACCESSIBILITY.md).
- `engine.js`: browser-only distribution catalogue, original eight-family kernels, input validation, dispatch, chart domains and worksheet API mapping.
- `advanced.js`: incomplete gamma and beta kernels, nine additional distribution families, safeguarded inverses and discrete log-space summation.
- `app.js`: DOM controls, result cards, SVG plots, input diagnostics, clipboard and direct-tail comparison.
- `probabilities-ui.js`: worked examples in the Probabilities & Quantiles section (`#probabilities`) that load the Distribution Explorer; it performs no calculation. The Start here module index (`#start-modules`) links every module with a one-line purpose.
- `parameters.js` and `parameters-ui.js`: three-scenario comparison, common plotting grids, one-factor sweeps, diagnostics and independent UI controls.
- `tests/parameters.test.cjs`: deterministic checks for all 16 parameterized distributions, shared grids, scenario deltas, sweeps and invalid inputs.
- `tails.js` and `tails-ui.js`: upper/lower-tail scans, non-exponentiated log-probabilities, binary64 diagnostics and inverse representation experiments.
- `tests/tails.test.cjs`: 20 independently generated mpmath log-tail fixtures and cross-family scan, boundary and inverse checks.
- `tests/engine.test.cjs`: dependency-free deterministic numerical checks across all 17 families.
- `tests/advanced.test.cjs`: independent fixed SciPy 1.17.0 observations, two cases per added family.
- `tests/edges.test.cjs`: preview-domain parameter edges, inverse brackets, expected representational limits and exact discrete probability jumps.

## Scope of increments 1–10

All 17 distribution surfaces: Standard Normal, Normal, Lognormal, Student t, Chi-square, F, Gamma, Beta, Exponential, Weibull, Uniform, Binomial, Poisson, Geometric, Negative Binomial, Hypergeometric and Discrete Uniform. The Explorer supports PDF/PMF, CDF, direct survival, lower- and upper-tail thresholds and linear/logarithmic plots. Browser inverse survival is not a claim that the corresponding VBA API exists: unsupported direct inverse worksheet calls are explicitly marked. Geometric counts failures before first success; discrete input thresholds must be safe integers. Original eight-family inverse probability inputs are interior binary64 values from 1e-300 to strictly below one. The nine additional families deliberately constrain inverse inputs to [1e-12, 1 − 1e-12] and continuous thresholds to |x| ≤ 1e100. These are exploratory preview limits, not VBA domains. Negative Binomial counts failures before the r-th success; Hypergeometric parameters follow the library order (sample size, population successes, population size). At extreme Beta shapes, an inverse threshold can round to a support boundary; a continuous-quantile diagnostic reports an attained-tail mismatch. The direct gamma/beta methods calculate the numerically preferred tail without subtracting from one, then complement it for the other tail. Hypergeometric sums both sides independently in log space. Poisson and Negative Binomial thresholds above 1e7 are treated as numerically saturated in the constrained preview parameter ranges.

All calculations are exploratory; this does not execute or certify VBA or Excel. Parameter domains are deliberately constrained, chart domains are finite and large discrete supports are sampled. Very small probabilities and transformed quantiles may underflow or round to a boundary. Infinite endpoint densities are omitted from the plot. Numeric outputs are rounded for readability, while formulas retain the parsed inputs. The tail table compares independent browser survival against subtraction of the browser CDF; it is not an Excel/VBA/Python accuracy benchmark. The normal-tail method uses a lower incomplete-gamma series and upper incomplete-gamma continued fraction with a log-domain prefactor, with bounded bisection for inverse tails.

## Parameter Effects

Available at `lab/#parameter-effects`. Compare three editable scenarios for the same family at a common threshold and inverse probability; A is the baseline. All 16 parameterized distributions have one-factor presets. Standard Normal is fixed, so use the Normal family for location or scale experiments. Overlay PDF/PMF, CDF or direct survival on a common linear or log-y scale; automatic windows combine the central windows, or use explicit bounds. A separate one-factor sweep evaluates up to 11 distinct values, holds all other A parameters fixed, and reports invalid or unresolved points without fabricating values. Survival multiples are unavailable if either tail is zero; quantile deltas are unavailable if a quantile is unresolved. The finite sweep is not a derivative or interpolated response. Discrete profiles use steps or sampled points; infinite densities and logarithmic zeros are omitted. Comparison tables retain diagnostics.

## Extreme Tails Lab

Available at `lab/#extreme-tails` (the existing `#tails` Normal comparison remains). All 17 families have upper/lower-tail scans with 2–81 points, linear or positive log-spaced thresholds, integer counts for discrete families, shared logarithmic probability plots and diagnostic tables. The direct log path retains the gamma/beta prefactors and continued fractions before exponentiation, with log-space hypergeometric sums and closed forms for other families. It does not change existing `evaluate()` or `quantile()` methods. When a mathematical tail is zero outside support, show −∞; if a finite log value cannot be evaluated, show unavailable, not a support zero. The normal/subnormal/underflow labels refer to binary64. The relative difference from subtraction is measured against the rounded direct value; it is not error against an independent oracle. The scan limits are |x| ≤ 1e100 (continuous), |k| ≤ 1e6 (discrete); parameter ranges remain unchanged. Positive probabilities whose logs cannot be represented are not reported as exact zeros.

The inverse experiment accepts log10(q) in [−1000, −1] for upper tails, and separately compares ordinary q, 1−q and an extended log-input inverse. Only Standard Normal, Normal, Lognormal, Exponential, Weibull and Geometric implement the extended route; the other families retain their existing inverse range. The attained log-tail error is reported only for continuous inverses, and unavailable routes remain unavailable. In discrete families the inverse is a jump threshold, not an equality. Extremely large transformed quantiles may exceed scan/attainment limits.

## Excel / VBA / Python Comparison

Available at `lab/#comparison`. The module exposes 91 retained cases from two public study grids, rather than inventing fresh Excel or VBA measurements. The 62-row function map, a study of PR #416, is pinned to its re-export of 2027-01-01 (PR #632): recorded Excel run 53156768991, Excel 16.0 build 20729, 64-bit. The 29-row historical study is pinned to the published source snapshot; its precise measured revision and environment are not asserted, and some values predate later VBA improvements. Both datasets retain the exact source formulas, decimal reference strings, and raw observation fields. The Python results are retained high-precision references, not a new Python execution. Suggested SciPy snippets are not measured SciPy results.

`comparison-build.cjs` generates `comparison-data.js` offline, verifying the source Git blob hashes and the exact generated output. The check fails if source evidence changes without reviewed provenance updates. Excel function-map values are decoded from exact binary64 bit strings; historical high/low pairs are summed in decimal before conversion to binary64, following the original analyzer. Absolute differences from the retained decimal reference use integer decimal arithmetic before conversion for display. Relative difference is undefined for a zero reference. Only explicitly mapped numerical formulas are replayed by the browser; out-of-domain parameters, compound formulas, unsupported operations and recorded errors remain unavailable. Search, filters, case drill-down, error comparisons and pinned source links distinguish observed, live, and unavailable routes. A selected comparison threshold is descriptive, not a certification contract.

## Discrete Distributions Lab

Available at `lab/#discrete`. Binomial, Poisson, Geometric, Negative Binomial, Hypergeometric and Discrete Uniform support real event thresholds with explicit floor and ceiling-minus-one conversions. A non-integer threshold has zero point mass; `P(X≤x)=F(floor(x))`, `P(X<x)=F(ceil(x)-1)`, and the corresponding survival values use the same integer. Mathematical support extensions are handled in the browser rather than emitting out-of-domain VBA calls. Geometric and Negative Binomial count failures. Worksheet formula examples map to existing integer-input APIs.

Quantiles display the two adjacent probabilities and check the smaller-tail bracket, with a separate warning for numerical proximity to a jump. Upper-tail inversion is browser-only for these families; no unavailable direct VBA inverse API is invented. Plots show consecutive counts (up to 121), with a right-continuous CDF or survival step profile, not a continuous density interpolation. Direct log-PMF uses bounded combinatorial products, closed forms and a log-factorial/Stirling expression for Poisson; it does not depend on the rounded PMF. Closed intervals are clipped to integer support and summed by log-sum-exp (up to 2,001 support points), alongside CDF and survival differences. Positive masses may underflow in binary64; the direct logarithm remains informative. The moments use closed forms. The default Binomial case is an illustrative independent, homogeneous default-count model, not a full portfolio credit model.

## Financial Risk Applications

Available at `lab/#financial-risk`. All four cases are educational one-period positive-loss models in a consistent monetary unit. Confidence is restricted to [0.90, 0.9999]. VaR is the lower quantile of loss, and Expected Shortfall is the integral of upper quantiles divided by the tail probability, equivalently `v + E[(L-v)+]/(1-p)` at a VaR threshold v.

- Market: Normal and Student t losses at identical mean and standard deviation. Student t scale is standard deviation times sqrt((df-2)/df); df is restricted to [2.1,100]. Analytical ES uses the density at the upper quantile. No time scaling or calibration.
- Credit: Binomial count for 1–2,000 independent homogeneous obligors; fixed EAD and LGD. The direct expected excess over the integer VaR is summed from log-PMF, correctly accounting for a partial quantile atom in ES. The reported difference VaR minus expected loss is descriptive, not regulatory capital. At zero LGD the monetary distribution is degenerate; the count remains random. No correlation, stochastic LGD, migration or discounting.
- Operational: N ~ Poisson(lambda), iid independent Gamma(shape, scale) severities, aggregate L. The conditional aggregate given N=n is Gamma(n*shape, scale). The n=0 atom is treated exactly; for x>=0 survival is the weighted sum of conditional survivals. The omitted frequency weight is bounded by the Poisson tail and omitted expected loss by EL times the shifted Poisson tail. Quantile and ES truncation intervals follow the lower mixture with omitted mass moved to zero; the true stop-loss objective is no more than the lower objective at its minimizer plus omitted mean divided by tail probability. These are analytical truncation bounds in exact arithmetic, evaluated numerically; they do not bound floating-point, special-function or model error. Preview frequency [0.1,8], shape [0.25,2], scale [1,1e8]; the mixture enforces the Gamma-kernel shape budget and rejects unresolved input combinations.
- Model risk: fixed mean and variance with Normal versus Student t VaR and ES at a confidence grid and selected level. Shape sensitivity is not a calibrated model-risk capital charge; the difference need not always be positive.

The displayed worksheet examples name existing probability kernels, not a new VBA risk API. No historical Excel execution, regulatory model approval, empirical calibration or capital certification is implied.

## Errors & Diagnostics

Available at `lab/#diagnostics`. This module separates a live diagnostic playground from the full retained error-behaviour study of issue #331 / PR #417. The snapshot contains all 2,431 observed rows across 112 public functions: 506 finite numeric returns, 1,648 #NUM! returns, 273 #VALUE! returns, three recorded return-type codes and one raised VBA error code. It is bound to the committed source grid and public API inventory, with an offline deterministic builder and CI freshness check. Observations are from corrected run 43967812085 (Excel 16.0 build 20710, 64-bit); this is not a new Excel run. Survey rows record the returned value only, not the optional Status argument. Non-scalar/type and raised-error codes are retained verbatim; numeric values are decoded from their exact binary64 bit patterns.

The playground supports 95 explicitly mapped public function names across the 17 families using the existing exploratory browser kernels, including discrete moments and log-PMF. Strict semicolon-separated numeric literals and probe tokens are parsed without eval or text/empty coercion; a nonzero literal rounded to zero is distinguished from a genuine zero. Validation failures explicitly disclose preview-domain limits. Diagnostics distinguish cancellation, subnormal and underflowed probabilities, exact support zeros where proved, infinite densities, nonfinite results, numerical ambiguity near discrete jumps, and unresolved inverse round-trips. Unknown classifications and unmapped operations remain explicit. Browser outcomes are not asserted equivalent to worksheet errors, and the measured survey includes deliberate exceptions and historically unsettled edge differences documented in #418.

The inventory supports filtering by API, class and recorded outcome, search, 50-row pagination, drill-down, raw observations, and loading mapped cases into the independent playground. No new Excel/VBA Status text, runtime certification or unsupported observations are manufactured.

## Validation Dashboard

Available at `lab/#validation-dashboard`. A read-only, deterministic projection of the retained Excel regression record, main and independent-holdout manifests, generated accuracy/holdout summaries, accuracy-contract registry, guarantee tiers, numerical-limitations register, API inventory, VERSION and release-readiness register. Original run date, full candidate SHA, Excel build, run ID and source/export identities are retained; the browser does not execute Excel or certify JavaScript. Runner identity is deliberately excluded. Exact, carried and stale binding states are read from the generated evidence-state block and cross-checked against the existing authoritative `render_readme_assurance.build_model()`, which verifies the actual candidate, source bytes and manifests. The projection is not a new certification algorithm.

The dashboard exposes coverage disposition, always-gating checks, per-family counts, complete contract details and holdout availability, target-miss exceptions, descriptive error-to-threshold ratios, numerical boundaries and retained release blockers. Ratios are calculated from rounded display values, never used to re-score official Decimal verdicts. A missing holdout row is not a holdout failure; a characterization-only row has no invented guarantee. Release readiness refers to the version and date in the retained readiness record, not a new release decision.

Regenerate after reviewed evidence changes with `node lab/validation-build.cjs --write`; `--check` fails on any stale generated data. The Lab workflow runs the deterministic check and the required Accuracy Gate runs `python lab/validation_verify.py` against the existing assurance model after the authoritative summaries and README checks, with full Git history. The builder includes source blob identities, validates registry/tier/summary consistency, and consumes only the generated README state rather than treating prose as an independent oracle. A documentation-only change does not relabel the Excel evidence as a fresh run.

## Run Register

Available at `lab/#run-register`. Explicit capture of current controls for nine experiment types: Distribution Explorer, Parameter Effects, extreme-tail scan and inverse, Discrete Distributions, Financial Risk, the diagnostic playground, a selected comparison case and a selected validation contract. Capture recalculates a bounded summary from the canonical inputs rather than scraping displayed numbers. The summary retains key numerical outputs and classifications, not every chart point or the full high-precision reference string. Restore controls to inspect the full current-version experiment. Replay recalculates without modifying the saved record, reports exact summary/classification equality and distinguishes source identity changes. Two saved runs of the same experiment type can be compared; differences are descriptive, not a validation verdict.

Records are stored in browser-origin localStorage under one Lab-specific key, only after an explicit Save or Import. The register has no network operations or telemetry. Storage is not encryption or a security boundary from other same-origin scripts; do not enter confidential or personal data. If storage is unavailable or invalid, or a concurrent tab changed it, the page warns and uses session memory without overwriting existing stored history. A confirmed Clear deletes the register key only. JSON exports stay on the user's device. Imports are untrusted, versioned and all-or-nothing: exact keys, known experiment types, bounded inputs, fixed summary fields, numeric values or explicit null/infinity sentinels, canonical timestamps, UUID-format IDs and source identities. At most 100 records and 1 MiB; conflicting duplicates reject the import, identical duplicates are skipped. Imports never execute experiments automatically. Imported claims are marked imported even if they claim local origin; replay is a separate user action. Arbitrary diagnostic text is rejected; use numeric literals or documented probe tokens. Source identity is the ordered Git blob SHA of 13 calculation/evidence files, including the register model. This conservative identity changes whenever any of those files change; a same-version replay does not establish independent accuracy.

Regenerate the source identity with `node lab/register-build.cjs --write` after reviewed calculation/evidence changes; `--check` is part of the existing Lab CI. This does not bind the browser to the retained Excel candidate or extend a VBA certification.

## Reproduce validation

```sh
node --check lab/advanced.js
node --check lab/engine.js
node --check lab/app.js
node --check lab/probabilities-ui.js
node --check lab/parameters.js
node --check lab/parameters-ui.js
node --check lab/tails.js
node --check lab/tails-ui.js
node lab/tests/engine.test.cjs
node lab/tests/advanced.test.cjs
node lab/tests/edges.test.cjs
node lab/tests/parameters.test.cjs
node lab/tests/tails.test.cjs
node lab/comparison-build.cjs --check
node lab/tests/comparison.test.cjs
node lab/tests/discrete.test.cjs
node lab/tests/risk.test.cjs
node lab/diagnostics-build.cjs --check
node lab/tests/diagnostics.test.cjs
node lab/validation-build.cjs --check
node lab/tests/validation.test.cjs
node lab/register-build.cjs --check
node lab/tests/register.test.cjs
node lab/tests/browser.smoke.cjs   # needs the playwright package and Chromium
```

The workflow `.github/workflows/probability-lab.yml` runs these checks on every pull request that touches the Lab, and on main. The browser smoke test opens the Lab in Chromium at desktop, phone and tablet sizes. It renders all 17 distributions in every quantile mode on linear and logarithmic scales, and runs Parameter Effects for all 16 families. It fails on a script error, an external request, a horizontal page scroll, a missing module anchor or an accepted invalid input. It also fails on an accessibility failure in the light or dark theme: an axe-core WCAG 2.2 A/AA violation, a contrast ratio below AA, a control Tab cannot reach, a focus with no visible indicator, or a keyboard trap.

Increment 1 passed 165 deterministic assertions. After integration of the additional families, the same suite expanded to 309 assertions; all passed in the authoring JavaScript runtime on 2026-12-09. A separate set of 90 comparisons with independent SciPy 1.17.0 reference values (18 parameter/threshold cases; PDF/PMF, CDF, survival, 95% quantile and 1% inverse survival) passed at a 2e-9 relative tolerance, with maximum observed relative difference 7.880831178507623e-13. They include fixed Normal reference values through z=37, inverse-tail checks, exact/closed-form examples, complement and inverse consistency, discrete quantile brackets, API mapping and invalid-input rejection. This is limited browser-engine evidence, not the repository's certified Excel regression or holdout suite. The edge suite passed 146 further checks, including 2 expected Beta thresholds rounded to one (explicit representational limitations, not accurate inversions); the largest relative attained-tail residual among the other continuous edge inverses was 2.2356181522429922e-13. Discrete inverse inputs numerically close to a jump produce a UI diagnostic. 71 distinct generated worksheet function names were checked against the committed public API inventory. The UI's static ID bindings were checked against its HTML; browser visual, keyboard, clipboard, mobile, deployment and full repository CI checks were outstanding at the time of the increment.

Increment 3: 809 deterministic parameter-effect checks passed in the authoring JavaScript runtime. They cover all 16 parameterized families, both inverse conventions, independent fixed Normal and Exponential examples, common-grid point fidelity, narrow curves, integer sweep deduplication, relational constraints and unresolved quantiles.

Increment 4: 251 deterministic checks passed in the authoring JavaScript runtime. Twenty natural-log probability reference observations were independently generated using mpmath 1.3.0 with 90 decimal digits (direct regularized gamma/beta tails, erfc or exact closed forms). All 20 matched within the absolute natural-log tolerance of 2e-8; maximum observed difference 4.547473508864641e-13. The checks include all 17 families, support zeros, cancellation, subnormal values, underflow, log-input inversion to 1e-1000 and input rejection. The subnormal hazard retains its unrounded logarithm, and attainment outside the preview scan range is explicitly disclosed. This is limited browser-model evidence, not VBA certification. The prior preview was published through PR #545; its real-browser workflow passed. This increment was delivered through PR #548 (merged 2026-12-09) with its own CI.

Increment 5: 643 deterministic comparison checks passed in the authoring JavaScript runtime. The generated snapshot reproduced byte-for-byte from the committed source texts. The inventory includes 91 cases, 87 recorded Excel values, 89 recorded VBA values, 73 browser replays and 81 suggested SciPy expressions. At the default 1e-12 descriptive threshold, 16 cases show a difference on at least one numerical route; 21 cases have at least one unavailable route. These counts describe the retained dataset, not the current VBA release or universal accuracy.

Increment 6: 570 deterministic checks passed in the authoring JavaScript runtime. All six families, integer/fractional event conventions, quantile brackets, direct log mass, interval identities, moments, plot bounds and invalid inputs were exercised. Independent closed-form and finite combinatorial fixtures include exact fair Binomial jumps, Hypergeometric probabilities and rare Geometric intervals. The largest observed absolute log-PMF difference versus the existing engine on the sampled ordinary cases was 1.0658141036401503e-14. This is exploratory numerical evidence, not a new Excel certification.

Increment 7: 485 deterministic financial-risk checks passed in the authoring JavaScript runtime. Independent local SciPy 1.17.0 references cover Normal and variance-matched Student t VaR/ES at 99% and a 79-term Poisson-Gamma mixture at 99.5% using scipy.optimize.brentq. Tests also cover discrete atom-adjusted ES, zero LGD, location/scale invariance, the compound zero atom, truncation budgets, monotonic survival, moment identities, model-risk sensitivity and invalid inputs. Reference mixture values are tested within the truncation intervals with an explicit 1e-6 absolute floating-point allowance. Not a VBA or regulatory certification.

Increment 8: 9,888 deterministic structural and functional assertions passed, covering all 2,431 retained observations, decoded numeric/error/type categories, mapped or explicitly unavailable browser replays, representative validation and numerical diagnostics, and filters. These are not 9,888 independent accuracy reference points; the assertions test the snapshot and replay pathways. The source and API blob identities match and the snapshot is reproducible byte-for-byte. The existing CI adds freshness, diagnostic suite and Chromium smoke tests.

Increment 9: the validation snapshot retains 180 registry rows (179 active PASS and one characterization-only), 84 independent-holdout PASS contracts over 659 observations, 3,023/3,023 retained Excel assertions, 1,859/1,859 claimed main-grid rows, two reported main-grid target misses and 11 numerical limitations. These are repository evidence counts from the retained records, not new Lab numerical reference points. The existing assurance validator remains the authoritative source-binding check. On the implementation head, 1,474 new dashboard assertions and all 13,191 prior assertions passed (14,665 combined); 34 additional DOM-shim checks passed. Three authoring-time negative controls rejected a changed guarantee, a contradictory measured-target tally and an unknown binding state. Snapshot regeneration was byte-identical. At the time of the increment, hosted execution of the new source-bound verifier and real-browser checks was still required.

Increment 10: 108 dedicated run-register assertions and all 14,665 prior assertions passed (14,773 combined). The 13-file replay identity regenerates byte-for-byte; 49 additional DOM/storage/file-input shim checks passed, covering all nine capture types, exact replay, invalid and duplicate imports, imported provenance, comparison, and clear/cancel behavior. The shim is not a real browser. The run-register model tests include capture/replay for all nine experiment types, all 17 Explorer families and six discrete families, all four risk applications, exact JSON round trips, schema and budget rejection, imported-claim replay, duplicate conflict rejection and same/different source identities. The new Chromium smoke coverage exercises persistence, file import/export, replay, comparison, and restoration; at the time of the increment, hosted results and publication still had to be checked before claiming completion.

## Remaining scope

- Screen-reader pass and checks on physical devices. Accessibility checks are automated in the Chromium smoke test (#557); [ACCESSIBILITY.md](ACCESSIBILITY.md) records what they cover and what remains manual.
- Extend Wiki and manual discoverability; verify public deployment of each new increment.

No production VBA, benchmark contracts, release artifacts or branch protection rules are modified. Existing CI is extended with Lab checks.
