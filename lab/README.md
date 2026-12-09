# Probability Lab — development preview

Issue [#520](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/520), scheduled for v1.0.2. This first increment is isolated from the current v1.0.1 release.

## Run locally

From the repository root, serve the repository with any static HTTP server, for example:

```sh
python -m http.server 8000 --bind 127.0.0.1
```

Open `http://127.0.0.1:8000/lab/` in a browser. All calculation, rendering and formula generation use local JavaScript, with no external runtime dependencies or data requests.

## Architecture

- `index.html`: responsive workspace and semantic page structure.
- `lab.css`: isolated navy/white/gold visual system.
- `engine.js`: browser-only distribution definitions, input validation, direct tails, inverse calculations, chart domains and worksheet API mapping.
- `app.js`: DOM controls, result cards, SVG plots, input diagnostics, clipboard and direct-tail comparison.
- `tests/engine.test.cjs`: dependency-free deterministic numerical checks.

## Scope of increment 1

Eight distribution surfaces: Standard Normal, Normal, Lognormal, Exponential, Weibull, Uniform, Geometric and Discrete Uniform. The Explorer supports PDF/PMF, CDF, direct survival, lower- and upper-tail thresholds and linear/logarithmic plots. Browser inverse survival is not a claim that the corresponding VBA API exists: unsupported direct inverse worksheet calls are explicitly marked. Geometric counts failures before first success; discrete input thresholds must be safe integers. Probability inputs are interior binary64 values from 1e-300 to strictly below one.

All calculations are exploratory; this does not execute or certify VBA or Excel. Parameter domains are deliberately constrained, chart domains are finite and large discrete supports are sampled. Very small probabilities and transformed quantiles may underflow or round to a boundary. Infinite endpoint densities are omitted from the plot. Numeric outputs are rounded for readability, while formulas retain the parsed inputs. The tail table compares independent browser survival against subtraction of the browser CDF; it is not an Excel/VBA/Python accuracy benchmark. The normal-tail method uses a lower incomplete-gamma series and upper incomplete-gamma continued fraction with a log-domain prefactor, with bounded bisection for inverse tails.

## Reproduce validation

```sh
node --check lab/engine.js
node --check lab/app.js
node lab/tests/engine.test.cjs
```

The first increment's 165 deterministic assertions passed in the authoring JavaScript runtime on 2026-12-09. They include fixed Normal reference values through z=37, inverse-tail checks, exact/closed-form examples, complement and inverse consistency, discrete quantile brackets, API mapping and invalid-input rejection. This is limited browser-engine evidence, not the repository's certified Excel regression or holdout suite. The UI's static ID bindings were checked against its HTML; browser visual, keyboard, clipboard, mobile, deployment and full repository CI checks remain outstanding.

## Remaining scope

- Nine remaining distribution surfaces and parameter effects.
- Source-bound Excel/VBA/Python evidence snapshot and cross-engine validation.
- Dedicated extreme-tail experiments, discrete diagnostics and risk applications.
- Local-only run register with validated JSON import/export.
- Full browser, accessibility, responsive and repository CI checks.
- Link the verified public lab URL in the root README and verify GitHub Pages publication after approved integration.

No production VBA, benchmark contracts, release artifacts or existing CI configuration are modified.
