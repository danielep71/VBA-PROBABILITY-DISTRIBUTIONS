# Probability Lab — development preview

Issue [#520](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/520), scheduled for v1.0.2. Development increments are isolated from the current v1.0.1 release.

## Run locally

From the repository root, serve the repository with any static HTTP server, for example:

```sh
python -m http.server 8000 --bind 127.0.0.1
```

Open `http://127.0.0.1:8000/lab/` in a browser. All calculation, rendering and formula generation use local JavaScript, with no external runtime dependencies or data requests.

## Architecture

- `index.html`: responsive workspace and semantic page structure.
- `lab.css`: isolated navy/white/gold visual system.
- `engine.js`: browser-only distribution catalogue, original eight-family kernels, input validation, dispatch, chart domains and worksheet API mapping.
- `advanced.js`: incomplete gamma and beta kernels, nine additional distribution families, safeguarded inverses and discrete log-space summation.
- `app.js`: DOM controls, result cards, SVG plots, input diagnostics, clipboard and direct-tail comparison.
- `parameters.js` and `parameters-ui.js`: three-scenario comparison, common plotting grids, one-factor sweeps, diagnostics and independent UI controls.
- `tests/parameters.test.cjs`: deterministic checks for all 16 parameterized distributions, shared grids, scenario deltas, sweeps and invalid inputs.
- `tests/engine.test.cjs`: dependency-free deterministic numerical checks across all 17 families.
- `tests/advanced.test.cjs`: independent fixed SciPy 1.17.0 observations, two cases per added family.
- `tests/edges.test.cjs`: preview-domain parameter edges, inverse brackets, expected representational limits and exact discrete probability jumps.

## Scope of increments 1–3

All 17 distribution surfaces: Standard Normal, Normal, Lognormal, Student t, Chi-square, F, Gamma, Beta, Exponential, Weibull, Uniform, Binomial, Poisson, Geometric, Negative Binomial, Hypergeometric and Discrete Uniform. The Explorer supports PDF/PMF, CDF, direct survival, lower- and upper-tail thresholds and linear/logarithmic plots. Browser inverse survival is not a claim that the corresponding VBA API exists: unsupported direct inverse worksheet calls are explicitly marked. Geometric counts failures before first success; discrete input thresholds must be safe integers. Original eight-family inverse probability inputs are interior binary64 values from 1e-300 to strictly below one. The nine additional families deliberately constrain inverse inputs to [1e-12, 1 − 1e-12] and continuous thresholds to |x| ≤ 1e100. These are exploratory preview limits, not VBA domains. Negative Binomial counts failures before the r-th success; Hypergeometric parameters follow the library order (sample size, population successes, population size). At extreme Beta shapes, an inverse threshold can round to a support boundary; a continuous-quantile diagnostic reports an attained-tail mismatch. The direct gamma/beta methods calculate the numerically preferred tail without subtracting from one, then complement it for the other tail. Hypergeometric sums both sides independently in log space. Poisson and Negative Binomial thresholds above 1e7 are treated as numerically saturated in the constrained preview parameter ranges.

All calculations are exploratory; this does not execute or certify VBA or Excel. Parameter domains are deliberately constrained, chart domains are finite and large discrete supports are sampled. Very small probabilities and transformed quantiles may underflow or round to a boundary. Infinite endpoint densities are omitted from the plot. Numeric outputs are rounded for readability, while formulas retain the parsed inputs. The tail table compares independent browser survival against subtraction of the browser CDF; it is not an Excel/VBA/Python accuracy benchmark. The normal-tail method uses a lower incomplete-gamma series and upper incomplete-gamma continued fraction with a log-domain prefactor, with bounded bisection for inverse tails.

## Parameter Effects

Available at `lab/#parameter-effects`. Compare three editable scenarios for the same family at a common threshold and inverse probability; A is the baseline. All 16 parameterized distributions have one-factor presets. Standard Normal is fixed, so use the Normal family for location or scale experiments. Overlay PDF/PMF, CDF or direct survival on a common linear or log-y scale; automatic windows combine the central windows, or use explicit bounds. A separate one-factor sweep evaluates up to 11 distinct values, holds all other A parameters fixed, and reports invalid or unresolved points without fabricating values. Survival multiples are unavailable if either tail is zero; quantile deltas are unavailable if a quantile is unresolved. The finite sweep is not a derivative or interpolated response. Discrete profiles use steps or sampled points; infinite densities and logarithmic zeros are omitted. Comparison tables retain diagnostics.

## Reproduce validation

```sh
node --check lab/advanced.js
node --check lab/engine.js
node --check lab/app.js
node --check lab/parameters.js
node --check lab/parameters-ui.js
node lab/tests/engine.test.cjs
node lab/tests/advanced.test.cjs
node lab/tests/edges.test.cjs
node lab/tests/parameters.test.cjs
node lab/tests/browser.smoke.cjs   # needs the playwright package and Chromium
```

The workflow `.github/workflows/probability-lab.yml` runs these checks on every pull request that touches the Lab, and on main. The browser smoke test opens the Lab in Chromium at desktop, phone and tablet sizes. It renders all 17 distributions in every quantile mode on linear and logarithmic scales, and runs Parameter Effects for all 16 families. It fails on a script error, an external request, a horizontal page scroll, a missing module anchor or an accepted invalid input.

Increment 1 passed 165 deterministic assertions. After integration of the additional families, the same suite expanded to 309 assertions; all passed in the authoring JavaScript runtime on 2026-12-09. A separate set of 90 comparisons with independent SciPy 1.17.0 reference values (18 parameter/threshold cases; PDF/PMF, CDF, survival, 95% quantile and 1% inverse survival) passed at a 2e-9 relative tolerance, with maximum observed relative difference 7.880831178507623e-13. They include fixed Normal reference values through z=37, inverse-tail checks, exact/closed-form examples, complement and inverse consistency, discrete quantile brackets, API mapping and invalid-input rejection. This is limited browser-engine evidence, not the repository's certified Excel regression or holdout suite. The edge suite passed 146 further checks, including 2 expected Beta thresholds rounded to one (explicit representational limitations, not accurate inversions); the largest relative attained-tail residual among the other continuous edge inverses was 2.2356181522429922e-13. Discrete inverse inputs numerically close to a jump produce a UI diagnostic. 71 distinct generated worksheet function names were checked against the committed public API inventory. The UI's static ID bindings were checked against its HTML; browser visual, keyboard, clipboard, mobile, deployment and full repository CI checks remain outstanding.

Increment 3: 809 deterministic parameter-effect checks passed in the authoring JavaScript runtime. They cover all 16 parameterized families, both inverse conventions, independent fixed Normal and Exponential examples, common-grid point fidelity, narrow curves, integer sweep deduplication, relational constraints and unresolved quantiles.

## Remaining scope

- Source-bound Excel/VBA/Python evidence snapshot and cross-engine validation.
- Dedicated extreme-tail experiments, discrete diagnostics and risk applications.
- Local-only run register with validated JSON import/export.
- Accessibility review and manual checks on physical devices; the automated Chromium smoke test does not replace them.
- Verify the public lab URL and navigation after preview integration; link from the Wiki after live verification.

No production VBA, benchmark contracts, release artifacts or existing CI configuration are modified.
