<div align="center">

# 📊 VBA Probability Distributions

### A transparent, tail-aware numerical probability library for pure Excel VBA

**Native special-function kernels · Stable probability algorithms · Direct survival functions · Safeguarded inverses · Discrete and continuous distributions · Regression and accuracy contracts**

<br>

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-64--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](#installation)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#installation)
[![Tails](https://img.shields.io/badge/Tails-Direct_survival_%C2%B7_Inverse_survival-1f3a5f?style=for-the-badge)](#why-direct-survival-functions-matter)
[![Release](https://img.shields.io/github/v/release/danielep71/VBA-PROBABILITY-DISTRIBUTIONS?style=for-the-badge&label=Release&color=2ea44f)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/latest)
<!-- BEGIN generated: assurance badges via benchmark/render_readme_assurance.py. Do not hand-edit. -->
[![Excel CI](https://img.shields.io/badge/Excel_Regression-3180%2F3180_PASS-2ea44f?style=for-the-badge)](docs/EXCEL_VBA_CI.md)
[![Accuracy Contracts](https://img.shields.io/badge/Accuracy_Contracts-179%2F179_PASS-2ea44f?style=for-the-badge)](benchmark/accuracy_summary.md)
[![Independent Holdout](https://img.shields.io/badge/Holdout-84%2F84_PASS-2ea44f?style=for-the-badge)](benchmark/holdout/holdout_summary.md)
<!-- END generated: assurance badges -->
[![License](https://img.shields.io/badge/License-MPL_2.0-2ea44f?style=for-the-badge)](LICENSE)

<br>

[![Last commit](https://img.shields.io/github/last-commit/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/main?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/commits/main)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-PROBABILITY-DISTRIBUTIONS%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-PROBABILITY-DISTRIBUTIONS%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20(14d))](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-PROBABILITY-DISTRIBUTIONS%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS)
[![Downloads](https://img.shields.io/github/downloads/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/total?style=flat-square&label=downloads&color=217346)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/latest)
[![P1 issues](https://img.shields.io/github/issues/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)
[![Stars](https://img.shields.io/github/stars/danielep71/VBA-PROBABILITY-DISTRIBUTIONS?style=flat-square&color=bf8700)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/stargazers)

<br>

**No add-in · No WorksheetFunction · No DLL · No installer · Reviewable source for every calculation**

[Project website](https://danielep71.github.io/VBA-PROBABILITY-DISTRIBUTIONS/)
&nbsp;·&nbsp;
[Probability Lab — development preview](https://danielep71.github.io/VBA-PROBABILITY-DISTRIBUTIONS/lab/)
&nbsp;·&nbsp;
[Quick start](#installation)
&nbsp;·&nbsp;
[Distributions](#-distribution-catalogue)
&nbsp;·&nbsp;
[Direct tails](#why-direct-survival-functions-matter)
&nbsp;·&nbsp;
[Validation](#-validation-and-numerical-assurance)
&nbsp;·&nbsp;
[Accuracy summary](benchmark/accuracy_summary.md)
&nbsp;·&nbsp;
[Limitations](#-scope-and-validation-boundary)
&nbsp;·&nbsp;
[User manual](docs/user-manual/v1.0.1/)
&nbsp;·&nbsp;
[Wiki](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki)

</div>

---

<p align="center">
  <img src="assets/banner.png"
       alt="VBA Probability Distributions: densities, distribution functions, direct tails and inverses for 17 distributions, 112 worksheet functions, native Excel VBA. The standard Normal density, with the lower 5% tail below z = −1.6449 shaded."
       width="100%">
</p>

---

> [!IMPORTANT]
> **This repository is a numerical library, not a thin wrapper around `Application.WorksheetFunction`.**
>
> Probability distributions, reusable special functions, direct tails, inverse solvers, validation, overflow and underflow handling, convergence policy, worksheet-error mapping, diagnostics, regression testing, and accuracy contracts are implemented as an inspectable numerical stack.

<div align="center">

<a id="assurance-at-a-glance"></a>

### 📐 Assurance at a glance

<!-- BEGIN generated: assurance table via benchmark/render_readme_assurance.py. Do not hand-edit. -->
| | |
|---:|:---|
| **112** | worksheet-facing `K_STATS_` functions across **17** distribution surfaces |
| **3,180** | of 3,180 deterministic VBA assertions passed in the retained Excel run on `0fbaa1c`; regression sources unchanged since |
| **13,005** | further VBA assertions declared in 8 study and slow production batteries, run on the Excel runner apart from the pull-request regression; their result is in each run's log, not in the retained record |
| **179** | active accuracy contracts (180 registry rows; 1 characterization-only): 179 PASS, 0 FAIL, 0 PENDING |
| **2,291** | observation rows; main grid 1,935: 1,935 claimed, 0 exempt, 0 without a disposition |
| **84** | of 84 contracts PASS on an **independent holdout** of 659 observations |
| **Certified** | v1.0.1 release |

*Generated by `benchmark/render_readme_assurance.py` from committed evidence; the Accuracy Gate fails if this block differs from a fresh render. Sources: [benchmark/PROVENANCE.md](benchmark/PROVENANCE.md#readme-assurance-block).*
<!-- END generated: assurance table -->

</div>

<!-- BEGIN generated: evidence state via benchmark/render_readme_assurance.py. Do not hand-edit. -->
**Evidence state.** Generated from the committed records listed in [benchmark/PROVENANCE.md](benchmark/PROVENANCE.md#readme-assurance-block). Documentation and tooling commits do not re-run Excel; the Excel evidence stays current only while the regression source content is unchanged.

- **Excel regression** — 3,180/3,180 assertions passed on `0fbaa1c` (Excel 16.0 build 20729, 64-bit; finished 2027-01-02). Regression sources are unchanged since that run.
- **Main-grid observations** — 2,291 rows bound to the current source by `observation_manifest.json` (exported from `0fbaa1c`).
- **Main-grid export certification** — certified by the retained Excel record.
- **Main-grid coverage** — complete: every one of 1,935 main-grid rows is claimed or exempt.
- **Contract verdicts** — 179 PASS, 0 FAIL, 0 KNOWN LIMITATION, 0 PENDING; 1 characterization-only. Verdicts are scored against each contract's guarantee; 1 passing contract(s) exceed the stricter measured target, which is reported and never gates ([#327](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/327)).
- **Independent holdout** — 84 PASS, 0 FAIL of 84 contracts on 659 observations bound to the current source.
- **Holdout export certification** — certified by the retained Excel record.
- **Release v1.0.1** — certified.
<!-- END generated: evidence state -->

## ✨ What this project is

**VBA Probability Distributions** is a self-contained numerical probability library for Microsoft Excel VBA.

It provides a consistent worksheet and VBA API for:

- probability densities and probability masses;
- natural-log probability masses for discrete distributions;
- cumulative distribution functions;
- direct survival functions;
- inverse cumulative distributions;
- inverse survival functions where implemented;
- stable interval probabilities;
- transformations and parameter conversions;
- analytical moments;
- reusable special functions;
- explicit numerical diagnostics.

The library is designed for:

- 📈 quantitative finance and financial-risk models;
- 🏦 banking, treasury, capital-markets, actuarial, and model-validation work;
- 🧪 independent control calculations and reconciliation workbooks;
- 🎲 simulation utilities and inverse-transform workflows;
- 🎓 university teaching and numerical demonstrations;
- ⚙️ controlled Excel environments that require transparent algorithms and predictable error behavior.

> **Positioning**
>
> A production-oriented numerical probability library for pure Excel VBA, designed for numerical reliability within explicitly tested domains. It emphasizes transparency, tail accuracy, auditability, consistent contracts, and reproducible validation rather than attempting to reproduce the full breadth or compiled performance of SciPy, R, Boost.Math, MATLAB, or commercial numerical platforms.

> [!NOTE]
> The public surface is described here by capability. Its exact size is generated from the frozen inventory in the [assurance block](#assurance-at-a-glance), so this description does not go out of date as the library evolves.

---

## 🌟 Why this repository is different

| Capability | Worksheet-function wrapper | Typical VBA helper collection | This project |
|---|:---:|:---:|:---:|
| Native distribution algorithms | — | Sometimes | ✅ |
| Reusable incomplete-beta and incomplete-gamma kernels | — | Rarely | ✅ |
| Direct upper-tail survival functions | Depends on Excel | Rarely | ✅ |
| Direct inverse-survival functions | Usually reconstructed as `INV(1-q)` | Rarely | ✅ |
| Safeguarded inverse solvers | Hidden | Rarely | ✅ |
| Cancellation-resistant `Log1p` / `Expm1` paths | Hidden | Rarely | ✅ |
| Loader-style discrete mass algorithms | Hidden | Rarely | ✅ |
| Explicit supported numerical domains | Hidden | Rarely | ✅ |
| Explicit overflow and non-convergence policy | — | Rarely | ✅ |
| Worksheet-safe `CVErr` results | Inconsistent from VBA | Varies | ✅ |
| Optional diagnostic status messages | — | Rarely | ✅ |
| Consolidated deterministic regression harness | — | Rarely | ✅ |
| Excel-driven regression workflow | — | Rarely | ✅ |
| Generated external accuracy contracts | — | Rarely | ✅ |
| Measured head-to-head comparison against Excel | — | — | ✅ |
| Evidence cryptographically bound to source | — | — | ✅ |
| Thresholds validated on a held-out sample | — | — | ✅ |
| No external numerical dependency | Excel runtime | Usually | ✅ |

This is not an attempt to replace general-purpose scientific-computing ecosystems. It is a focused effort to bring **transparent, reusable, numerically serious probability infrastructure** to native Excel VBA.

---

## 🏦 Why pure VBA

In banking, insurance and consulting, the machine that runs a risk or valuation workbook often cannot run anything else. IT security policy commonly blocks add-ins, DLLs, Python and R, and analysts rarely have administrator rights. A model that depends on any of them cannot be shared, reviewed or reproduced where it is used.

This library is written entirely in VBA. Its modules travel inside the workbook, so the model, its numerical code and what a reviewer inspects are the same file. Nothing is installed, and the code behind every probability can be read in the VBA editor.

### Where the numerical work goes

Binary64 (IEEE 754 `Double`) arithmetic is easy to get right in the centre of a distribution and hard in its tails, which is where risk figures come from. Three examples of defects found, studied and repaired here, each with a frozen design and Excel evidence:

- **Normal upper tail beyond `z = 3`.** The former Hart/West kernel was accurate only in absolute terms: up to 2.9E-9 relative error between `z = 3` and 7.07. It was replaced by a rational approximation below 3, a continued fraction above, and an exactly split exponential. The standard normal survival now holds 5E-15 for `|z| <= 6` ([#72](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/72), [`benchmark/normal_tail_study/`](benchmark/normal_tail_study/)).
- **Student t at large degrees of freedom.** The tails lost accuracy from `df = 1E5`. A large-df expansion and a polished inverse now hold 5E-15 for `df` from `1E5` to `1E8` and `|t| <= 8` ([#34](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/34), [`benchmark/student_t_large_df_study/`](benchmark/student_t_large_df_study/)). A further defect of the inverse just inside `|q| = 8` was fixed afterwards ([#213](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/213)).
- **Gamma and Chi-square at small, off-grid shapes.** The incomplete-gamma prefactor inherited about 1E-14 from its Stirling-error term, three times the 3E-15 contract. After the fix, the preregistered holdout measures at most 2.3E-15 ([#23](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/23), [`benchmark/gamma_series_small_shape/`](benchmark/gamma_series_small_shape/)).

The [assurance block](#assurance-at-a-glance) at the top shows which contracts hold today and the state of the release.

### Trade-offs

| Strength | Cost |
|---|---|
| Runs in desktop Excel with VBA enabled, with no installation and no administrator rights. The retained evidence covers 64-bit Office on Windows. | VBA is interpreted. Monte Carlo runs over millions of scenarios are much slower than in C++, C# or Python. |
| Upper tails are computed directly, not as `1 - CDF`, so small probabilities keep their relative accuracy. | Accuracy is claimed only inside documented, tested domains. Outside them a function returns an error or is less accurate. |
| Each accuracy contract is measured in real Excel, on observations bound to the exact source. | The VBA editor has no package manager, refactoring or test runner. The repository's Python tooling and CI make up for part of that, at the cost of a second toolchain. |
| A second, readable implementation for model validation, to reconcile against a core risk system. | The audience is narrow: work that has to live in Excel, mostly quantitative finance, risk and actuarial. |

---

## 🧭 At a glance

<table>
<tr>
<td width="33%" valign="top">

### 🧠 Native numerical engine

Shared constants, stable elementary functions, special functions, continuous and discrete probability kernels, tail evaluators, and inverse solvers are implemented directly in VBA.

</td>
<td width="33%" valign="top">

### 🎯 Tail-aware calculations

Small upper-tail probabilities are evaluated directly rather than reconstructed as `1 - CDF`, avoiding catastrophic cancellation.

</td>
<td width="33%" valign="top">

### 🛡️ Explicit contracts

Invalid domains, unsupported magnitudes, predictable overflow, valid underflow, non-convergence, and unexpected runtime failures are classified deliberately.

</td>
</tr>
<tr>
<td width="33%" valign="top">

### 🧩 Consistent public API

Worksheet-facing functions use common naming, validation, diagnostics, return values, and documented parameterization.

</td>
<td width="33%" valign="top">

### 🧪 Evidence-led development

Known values, identities, tails, inverse round-trips, historical defects, and independent accuracy contracts are maintained as reusable test assets.

</td>
<td width="33%" valign="top">

### 📦 Frictionless deployment

Import standard `.bas` modules, compile the VBA project, and use the functions. No installer, add-in, DLL, or non-standard reference is required.

</td>
</tr>
</table>

---

# 🧩 Distribution catalogue

![Distribution map: eleven continuous and six discrete API surfaces, with mathematical supports and illustrative use cases.](assets/distribution-map.png)

*Capabilities released in v1.0.0 and unchanged in v1.0.1. Mathematical support is distinct from the validated numerical domain; examples do not establish model suitability.*

[Open editable SVG](assets/distribution-map.svg) · [Read the accessible map and parameter conventions](docs/visuals/distribution-map.md)

[Choosing a distribution](docs/visuals/choosing-distribution.md): candidate families by variable type, support and modelling assumptions.

## Normal and lognormal family

| Distribution surface | Density | CDF | Survival | Inverse CDF | Inverse survival | Additional operations |
|---|:---:|:---:|:---:|:---:|:---:|---|
| Standard Normal API | ✅ | ✅ | ✅ | ✅ | ✅ | Stable interval probability, fast inverse helper |
| Normal | ✅ | ✅ | ✅ | ✅ | ✅ | Z-score, stable interval probability |
| Lognormal | ✅ | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation, parameter conversion |

## Classical test-statistic family

| Distribution | Density | CDF | Survival | Inverse CDF |
|---|:---:|:---:|:---:|:---:|
| Student t | ✅ | ✅ | ✅ | ✅ |
| Chi-square | ✅ | ✅ | ✅ | ✅ |
| F | ✅ | ✅ | ✅ | ✅ |

## Other continuous distributions

| Distribution | Density | CDF | Survival | Inverse CDF | Moments |
|---|:---:|:---:|:---:|:---:|:---:|
| Gamma | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Beta | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Exponential | ✅ | ✅ | ✅ | ✅ | — |
| Weibull | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Uniform | ✅ | ✅ | ✅ | ✅ | — |

## Discrete distributions

| Distribution | PMF | LogPMF | CDF | Survival | Inverse CDF | Moments |
|---|:---:|:---:|:---:|:---:|:---:|---|
| Binomial | ✅ | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Poisson | ✅ | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Geometric | ✅ | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Negative Binomial | ✅ | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Hypergeometric | ✅ | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |
| Discrete Uniform | ✅ | ✅ | ✅ | ✅ | ✅ | Mean, variance, standard deviation |

### Discrete parameterization

- **Binomial** — `NumberSuccesses`, `Trials`, `ProbSuccess`.
- **Poisson** — `NumberEvents`, `Mean`, where `Mean` is the Poisson intensity \(\lambda\).
- **Geometric** — `NumberFailures`, `ProbSuccess`; the random variable counts failures before the first success and has support \(0,1,2,\ldots\).
- **Negative Binomial** — `NumberFailures`, `NumberSuccesses`, `ProbSuccess`; the random variable counts failures before the `NumberSuccesses`-th success.
- **Hypergeometric** — `SampleSuccesses`, `SampleSize`, `PopulationSuccesses`, `PopulationSize`; sampling is without replacement.
- **Discrete Uniform** — `X`, `LowerBound`, `UpperBound`; the support contains every integer from the truncated lower bound through the truncated upper bound, inclusive.

The catalogue is described by **capability**; the function count is in the [assurance block](#assurance-at-a-glance).

---

<a id="installation"></a>

# ⚡ Quick start

The current release is **[v1.0.1](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/tag/v1.0.1)**. Download `VBA-Probability-Distributions-1.0.1.zip` from that page and verify it as [INSTALLATION.md](INSTALLATION.md#release-bundle) describes, or take the files from the `v1.0.1` tag. The `main` branch is development source.

Coming from Excel's own functions? [The function map](docs/PUBLIC_API.md#coming-from-excels-functions) gives, for each of `NORM.DIST`, `T.INV`, `CHISQ.DIST.RT`, `GAMMA.DIST`, `BINOM.INV` and the others, the `K_STATS_` call that replaces it, what differs in argument order or parameterization, and an example evaluated on both sides.

### From inputs to results

![Six steps from a question to a checked result: choose the distribution, supply its parameters, select the function and the tail, calculate in a worksheet or in VBA, interpret the result and handle #NUM! and #VALUE! with the Status message. Worked example: the 95th percentile of a Gamma waiting time with shape 2 and scale 1.5 is 7.1158.](assets/inputs-to-results.png)

One worked example through the six steps, from the choice of a distribution to the handling of errors.
[Accessible explanation and step table](docs/visuals/inputs-to-results.md) · [Editable SVG](assets/inputs-to-results.svg).

## 1. Import the production modules

Import the files in this order:

```text
src/modules/M_STATS_PROBDIST_CORE.bas
src/modules/M_STATS_PROBDIST_SPECIALFUNCS.bas
src/modules/M_STATS_PROBDIST_NORMALFAMILY.bas
src/modules/M_STATS_PROBDIST_TFAMILY.bas
src/modules/M_STATS_PROBDIST_CONTINUOUS.bas
src/modules/M_STATS_PROBDIST_DISCRETE.bas
```

Then choose:

```text
VBA Editor → Debug → Compile VBAProject
```

Save the workbook as `.xlsm` or `.xlsb`.

## 2. Use the functions from a worksheet

### Read density, probability and quantiles visually

![Standard Normal density, cumulative, survival and quantile at the same threshold z=1, with left and right probability areas.](assets/probability-functions.png)

Density is a height; probability is an area under the density. The four panels use the same Standard Normal example and full-precision probability for inversion.
[Accessible explanation and worksheet examples](docs/visuals/probability-functions.md) · [Editable SVG](assets/probability-functions.svg).

### Why small upper tails need the direct function

![Relative error of 1 − F(z) and of direct Survival for the Standard Normal upper tail against an 80-digit reference: 1 − F(z) rounds to zero at z = 8.3, direct Survival stays below 2e-13 up to z = 37 and loses digits only in the subnormal range near its underflow.](assets/tail-aware.png)

Subtracting a rounded cumulative probability from one loses a small upper tail long before it leaves the Double range; the direct Survival function keeps it far deeper, until the Double range itself runs out. Binary64 illustration, not certified accuracy.
[Accessible explanation and worksheet mapping](docs/visuals/tail-aware.md) · [Editable SVG](assets/tail-aware.svg).

### How parameters change a distribution

![Six small multiples varying one parameter at a time: Normal Mean and StdDev, Student t DegreesFreedom, Gamma Shape and ScaleParam, and Poisson Mean, with a table of each effect.](assets/parameter-effects.png)

Each panel varies one public-API parameter over three values and fixes the others; Gamma uses a scale, not a rate. Density heights are not probabilities. Binary64 illustration, not certified accuracy.
[Accessible explanation and worksheet mapping](docs/visuals/parameter-effects.md) · [Editable SVG](assets/parameter-effects.svg).

Four explanatory diagrams (module map, anatomy of a call, accuracy tiers, evidence pipeline) are described in [docs/visuals/wiki-diagrams.md](docs/visuals/wiki-diagrams.md).

Screenshots of nine sheets of the demo workbook, as desktop Excel computed them, are in [docs/visuals/demo-screenshots.md](docs/visuals/demo-screenshots.md).

### Anatomy of a demo worksheet

![The Comparison sheet of the demo workbook with ten numbered parts: navigation, editable inputs, how to read it, input status, Excel's and the library's formulas with their values, the 50-digit mpmath and SciPy references, the grades against the reference, provenance, the correct-digits chart and the table of every case.](assets/worksheet-anatomy.png)

One executed page of the demo workbook with its parts numbered: Excel's `1-NORM.S.DIST(8,TRUE)` returns 0, the library's `K_STATS_NormalStandard_Survival(8)` keeps 15.8 correct digits against a 50-digit reference. One Excel run, documentation and not evidence.
[Accessible explanation, provenance and how to reproduce it](docs/visuals/worksheet-anatomy.md) · [Editable SVG](assets/worksheet-anatomy.svg).

### Standard Normal cumulative probability

```excel
=K_STATS_NormalStandard_Cumulative(1.64485362695147)
```

Returns approximately `0.95`.

### General Normal quantile

```excel
=K_STATS_Normal_InverseCumulative(0.99,100,15)
```

Returns the 99th percentile of a Normal distribution with mean `100` and standard deviation `15`.

### Direct Normal upper-tail quantile

```excel
=K_STATS_NormalStandard_InverseSurvival(1E-18)
```

Returns the threshold associated with an upper-tail exceedance probability of `1E-18` without forming `1 - 1E-18`.
This region is measured, not assumed: the external grid carries `deep_tail` contracts down to `q = 1E-300`, and the
observed relative error there is about `2E-16` for the standard-normal inverses (`5E-15` for the lognormal form),
validated on an independent holdout. The former transition at `PROB_CDF_SPLIT` (`q` near `1E-12`, `z` near `7.03`)
no longer exists: the normal-tail repair (#72) removed that split, and the `split_boundary` contract that still
covers the region measures about `5E-17` for the standard-normal inverses on the main grid (`4E-16` for the
lognormal form) and at most about `1.2E-15` on the holdout.

### Student t survival probability

```excel
=K_STATS_StudentT_Survival(3,12)
```

Returns the right-tail probability directly.

### Gamma quantile

```excel
=K_STATS_Gamma_InverseCumulative(0.99,3,2)
```

Returns the 99th percentile of a Gamma distribution with shape `3` and scale `2`.

### Binomial probability mass

```excel
=K_STATS_Binomial_PMF(7,20,0.35)
```

Returns \(P(X=7)\) for \(X\sim\mathrm{Binomial}(20,0.35)\).

### Binomial direct survival probability

```excel
=K_STATS_Binomial_Survival(14,20,0.35)
```

Returns \(P(X>14)\) directly.

### Poisson cumulative probability

```excel
=K_STATS_Poisson_Cumulative(12,8.5)
```

Returns \(P(X\le 12)\) for a Poisson variable with mean `8.5`.

### Poisson quantile

```excel
=K_STATS_Poisson_InverseCumulative(0.99,25)
```

Returns the smallest integer \(k\) such that \(P(X\le k)\ge 0.99\).

### Geometric probability

```excel
=K_STATS_Geometric_Cumulative(4,0.2)
```

Returns the probability of observing at most four failures before the first success.

### Negative Binomial cumulative probability

```excel
=K_STATS_NegativeBinomial_Cumulative(5,3,0.4)
```

Returns the probability of observing at most five failures before the third success.

### Hypergeometric probability mass

```excel
=K_STATS_Hypergeometric_PMF(4,10,20,100)
```

Returns the probability of observing four successes in a sample of ten drawn without replacement from a population of 100 containing 20 successes.

### Discrete Uniform cumulative probability

```excel
=K_STATS_DiscreteUniform_Cumulative(2.8,-3,5)
```

Returns the probability that an integer-valued uniform variable on `{-3,-2,...,5}` is at most `2.8`. The CDF uses the mathematically correct floor-based step behavior.

## 3. Call the library from VBA

```vba
Option Explicit

Public Sub Example_PoissonQuantile()
'
'=======================================================================' Example_PoissonQuantile
'------------------------------------------------------------------------------
' PURPOSE
'   Demonstrates a worksheet-facing probability-distribution call from VBA,
'   including explicit diagnostic handling.
'
' DEPENDENCIES
'   - K_STATS_Poisson_InverseCumulative
'======================================================================='
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result              As Variant          'Calculated Poisson quantile
    Dim Status              As String           'Detailed diagnostic message

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Calculate the 99th percentile of a Poisson distribution with mean 25
        Result = K_STATS_Poisson_InverseCumulative(0.99, 25#, Status)

'------------------------------------------------------------------------------
' HANDLE RESULT
'------------------------------------------------------------------------------
    'Report a controlled numerical failure
        If IsError(Result) Then
            Debug.Print "Calculation failed: " & Status
            Exit Sub
        End If

    'Report the valid integer-valued Double result
        Debug.Print "Poisson quantile: "; CDbl(Result)
End Sub
```

---

<a id="why-direct-survival-functions-matter"></a>

# 🎯 Why direct survival functions matter

Mathematically:

```text
Survival(x) = 1 - CDF(x)
```

Numerically, that subtraction may destroy the requested result when `CDF(x)` has already rounded to exactly `1`.

The comparison below measures the listed `1 - CDF` expressions, which can lose the tail. It does not establish that Excel cannot compute these probabilities by another route. For example, normal symmetry gives `NORM.S.DIST(-z,TRUE)`; Exponential and Weibull tails also have direct elementary formulas. This library provides a consistent direct-survival API so callers need not construct those alternatives.

| Upper tail | In Excel | Correct digits | This library | True value |
|---|---|---:|---:|---|
| Standard normal, `z = 8` | `1-NORM.S.DIST(8,TRUE)` | **0** | full | `6.22e-16` |
| Standard normal, `z = 15` | `1-NORM.S.DIST(15,TRUE)` | **0** | full | `3.67e-51` |
| Exponential, `x = 50` | `1-EXPON.DIST(50,1,TRUE)` | **0** | full | `1.93e-22` |
| Weibull, `x = 10` | `1-WEIBULL.DIST(10,2,1,TRUE)` | **0** | 13 | `3.72e-44` |
| Gamma, `x = 60` | `1-GAMMA.DIST(60,2,1,TRUE)` | **0** | 14 | `5.34e-25` |
| Poisson, `k = 60` | `1-POISSON.DIST(60,2,TRUE)` | **0** | 14 | `6.35e-67` |
| Binomial, `k = 90` | `1-BINOM.DIST(90,100,0.5,TRUE)` | **0** | 13 | `1.66e-18` |
| Lognormal, deep tail | `1-LOGNORM.DIST(2981,0,1,TRUE)` | **0** | 15 | `6.22e-16` |

**Zero correct digits** is not a rounding difference. At `z = 15` the expression
returns exactly `0` against a true value of `3.67e-51`. The library returns the
right answer:

```excel
=K_STATS_NormalStandard_Survival(15)     ' 3.67096619931E-51
```

A further four common needs have **no Excel function at all**: inverse survival,
uniform and discrete-uniform distribution functions, and log-mass for any
discrete family.

### And against SciPy, on the same cases

The demo workbook's Comparison sheet grades a third implementation on the same 29 cases: SciPy 1.17.1, against the same 50-digit mpmath reference. On these cases, counting a difference of one correct digit or more:

| Outcome | Cases |
|---|---:|
| Library and SciPy within one digit | 22 |
| Library ahead | 5 |
| SciPy ahead | 2 |

The library is ahead on the standard normal survival at `z = 8` (15.8 against 14.2 correct digits) and `z = 15` (16.0 against 13.8), the deep chi-square survival (16.0 against 14.2), the deep gamma survival (16.0 against 14.9) and the deep Poisson survival (15.4 against 13.5). SciPy is ahead on the deep Weibull survival (16.0 against 13.4) and the deep binomial survival (15.9 against 14.6).

These are 29 selected cases, chosen to show difficult tails, with one value each; they are not a systematic study of SciPy, and near 16 digits a difference of one or two digits rarely matters in use. The numbers come from one recorded run, kept in [`benchmark/excel_comparison/scipy_comparison_47860207443.json`](benchmark/excel_comparison/scipy_comparison_47860207443.json).

<!-- BEGIN excel-floor note: generated by benchmark/excel_function_map/floor_check.py. Do not hand-edit. -->
> [!NOTE]
> Measured in Excel at **1587 points** of the certified grids, on 59 functions with an Excel counterpart, the library is less accurate than Excel above the floor of 1E-12 at **0**. Excel is above 1E-13 at 145 of the points, the library at 1. A further 61 points are not compared because Excel returns an error there. The comparison, its rule and a table by family are in [`CONTRIBUTING.md`](CONTRIBUTING.md#excel-as-the-floor) and [`benchmark/excel_function_map/`](benchmark/excel_function_map/); approximations by design, such as the fast normal inverse, are outside it.
<!-- END excel-floor note -->

For example:

```vba
1# - K_STATS_StudentT_Cumulative(X, DegreesFreedom)
```

may return zero even when the true upper tail is still representable.

The library therefore exposes direct survival functions for the relevant continuous and discrete distributions:

```excel
=K_STATS_NormalStandard_Survival(Z)
=K_STATS_Normal_Survival(X,Mean,StdDev)
=K_STATS_Lognormal_Survival(X,MeanLog,StdDevLog)
=K_STATS_StudentT_Survival(X,DegreesFreedom)
=K_STATS_ChiSquare_Survival(X,DegreesFreedom)
=K_STATS_F_Survival(X,DegreesFreedom1,DegreesFreedom2)
=K_STATS_Gamma_Survival(X,Shape,ScaleParam)
=K_STATS_Beta_Survival(X,Alpha,Beta)
=K_STATS_Exponential_Survival(X,Lambda)
=K_STATS_Weibull_Survival(X,Shape,ScaleParam)
=K_STATS_Uniform_Survival(X,LowerBound,UpperBound)
=K_STATS_Binomial_Survival(NumberSuccesses,Trials,ProbSuccess)
=K_STATS_Poisson_Survival(NumberEvents,Mean)
=K_STATS_Geometric_Survival(NumberFailures,ProbSuccess)
=K_STATS_NegativeBinomial_Survival(NumberFailures,NumberSuccesses,ProbSuccess)
=K_STATS_Hypergeometric_Survival(SampleSuccesses,SampleSize,PopulationSuccesses,PopulationSize)
=K_STATS_DiscreteUniform_Survival(X,LowerBound,UpperBound)
```

## Direct inverse survival

The same information-loss issue appears in reverse.

A small exceedance probability `q` is often converted to a threshold through:

```text
InverseCDF(1 - q)
```

When `q` is below machine resolution near one, `1 - q` rounds to exactly `1`, even though the required quantile remains finite.

The Normal family therefore exposes direct inverse-survival functions:

```excel
=K_STATS_NormalStandard_InverseSurvival(q)
=K_STATS_Normal_InverseSurvival(q,Mean,StdDev)
=K_STATS_Lognormal_InverseSurvival(q,MeanLog,StdDevLog)
```

> [!TIP]
> Use a direct survival function when the requested output is a small upper-tail probability. Use a direct inverse-survival function when the input itself is a small exceedance probability.

---

# 🏗️ Numerical architecture

```mermaid
flowchart TD
    classDef entry fill:#217346,color:#ffffff,stroke:#185c37,stroke-width:2px
    classDef family fill:#eaf6ef,color:#172b1f,stroke:#217346,stroke-width:1.5px
    classDef kernel fill:#f5efff,color:#2d1b4e,stroke:#6f42c1,stroke-width:1.5px
    classDef core fill:#eef5ff,color:#102a43,stroke:#0969da,stroke-width:1.5px
    classDef test fill:#fff4e5,color:#4b2e00,stroke:#d97706,stroke-width:1.5px
    classDef assurance fill:#fff0f3,color:#4a1020,stroke:#c2185b,stroke-width:1.5px

    WS[Excel worksheet formulas]:::entry
    VBA[VBA analytical models]:::entry

    NF[M_STATS_PROBDIST_NORMALFAMILY]:::family
    TF[M_STATS_PROBDIST_TFAMILY]:::family
    CT[M_STATS_PROBDIST_CONTINUOUS]:::family
    DS[M_STATS_PROBDIST_DISCRETE]:::family

    SF[M_STATS_PROBDIST_SPECIALFUNCS]:::kernel
    CORE[M_STATS_PROBDIST_CORE]:::core
    TEST[M_STATS_PROBDIST_TEST]:::test

    CI[Windows + Excel regression workflow]:::assurance
    BENCH[External benchmark and accuracy contracts]:::assurance

    WS --> NF
    WS --> TF
    WS --> CT
    WS --> DS

    VBA --> NF
    VBA --> TF
    VBA --> CT
    VBA --> DS

    NF --> SF
    NF --> CORE
    TF --> SF
    TF --> CORE
    CT --> SF
    CT --> CORE
    DS --> SF
    DS --> CORE
    SF --> CORE

    TEST --> CORE
    TEST --> SF
    TEST --> NF
    TEST --> TF
    TEST --> CT
    TEST --> DS

    CI --> TEST
    BENCH --> NF
    BENCH --> TF
    BENCH --> CT
    BENCH --> DS
    BENCH --> SF
```

## Layer 1 — Core numerical infrastructure

`M_STATS_PROBDIST_CORE` owns:

- correctly represented mathematical constants;
- finite-value and supported-magnitude predicates;
- guarded addition, multiplication, division, affine transforms, and exponentiation;
- cancellation-resistant `PROB_Log1p` and `PROB_Expm1`;
- `PROB_ExpNegHalfSquare`, which evaluates `exp(-z²/2)` without first rounding `z²`;
- the raw inverse-normal seed kernel;
- diagnostic status handling.

The internal module uses `Option Private Module`, keeping project-scoped `PROB_*` helpers available inside the VBA project while hiding them from the worksheet Function Wizard.

## Layer 2 — Special functions

`M_STATS_PROBDIST_SPECIALFUNCS` provides distribution-independent kernels:

- the standard normal upper tail `PROB_NormalUpperTail`, shared by the Normal family and the large-df Student t route;
- log-gamma;
- stable half-step log-gamma differences;
- log-beta;
- stable unbalanced-argument handling;
- log-combination support;
- Stirling error;
- regularized incomplete beta;
- inverse regularized incomplete beta;
- regularized incomplete gamma `P` and `Q`;
- inverse regularized incomplete gamma;
- series and continued-fraction evaluators with explicit convergence contracts.

## Layer 3 — Distribution families

The worksheet-facing modules are:

- `M_STATS_PROBDIST_NORMALFAMILY`
- `M_STATS_PROBDIST_TFAMILY`
- `M_STATS_PROBDIST_CONTINUOUS`
- `M_STATS_PROBDIST_DISCRETE`

They own parameterization, public validation, support-edge behavior, stable reconstruction, worksheet-error mapping, and the `K_STATS_*` API.

## Layer 4 — Regression harness

`M_STATS_PROBDIST_TEST` owns:

- suite orchestration;
- assertion helpers;
- independent reference values;
- complement and symmetry identities;
- inverse round-trips;
- regression cases;
- error-code verification;
- final green-or-red verdict.

## Layer 5 — Automated and external assurance

The repository contains two additional assurance channels:

1. **Excel regression automation** through a self-hosted Windows runner, desktop Excel, PowerShell, and COM.
2. **External accuracy contracts** generated from exported numerical results and summarized in `benchmark/accuracy_summary.md`.

Every accuracy contract has two numbers ([#327](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/327)). The **guarantee** is what the release promises and what the Accuracy Gate enforces: at most 1E-13 relative error for densities, CDFs and survivals, 1E-12 for inverses, or the contract's own looser bound where it has one. The **measured target** is the contract's registry threshold, often 5E-15: what the code achieves today. It is reported beside every verdict and never blocks a release on its own. Inputs in a worksheet rarely carry more than a few significant digits, so the difference between 5E-15 and 1E-13 is not visible in use. It was costing speed and release time.

Some properties gate whatever the tier: no silent wrong value (a result off by more than 1E-6, or an exact 0 or 1 where the true value differs), monotone CDFs, survivals and inverses, `P + Q = 1` within the two guarantees, and the documented `#NUM!`/`#VALUE!` behavior. [`benchmark/accuracy_tiers.py`](benchmark/accuracy_tiers.py) derives every guarantee from the registry by that rule; nobody sets one by hand.

These layers complement each other:

- VBA tests protect behavior, contracts, edge cases, and historical regressions.
- External benchmarks measure numerical error against independently generated references.
- CI makes the regression workflow repeatable when an appropriately configured runner is online.

---

# 🧠 Numerical design

The implementation uses established numerical ideas adapted carefully to VBA.

| Area | Numerical treatment |
|---|---|
| Standard Normal CDF and tails | Shared upper-tail kernel: rational approximation below `z = 3`, Laplace continued fraction above, times a split `exp(-z²/2)`; full relative precision in the tail |
| Standard Normal inverse | Acklam seed with one Halley refinement step, on the smaller tail and from 0.5 around the median |
| Small logarithmic increments | `PROB_Log1p` |
| Small exponential differences | `PROB_Expm1` |
| Gamma normalization | Lanczos-style log-gamma |
| Large-parameter Gamma ratios | Stable log-gamma difference paths |
| Beta normalization | Log-beta with balanced and unbalanced branches |
| Incomplete beta | Paired arguments and modified-Lentz continued fractions |
| Incomplete gamma | A binary64 lower series below `X = A + 1` and continued fraction from it, wherever the directly computed tail can be trusted (#314). Elsewhere a scaled double-double series and continued fraction, with Q below `X = A + 1` taken from log P (#26) |
| Inverse beta/gamma | Safeguarded Newton iteration with bisection fallback |
| Student t tails | Closed forms where available; order-5 large-df expansion for `df >= 1E5` and `\|t\| <= 8`; incomplete-beta transformation otherwise |
| Student t inverse | Cornish-Fisher seed, safeguarded Newton with bisection, then up to three Newton polish steps on the large-df route |
| F arguments | Log-ratio logistic pair without unsafe ratio formation |
| Weibull moments | Log-domain reconstruction and large-shape cancellation control |
| Uniform full-range bounds | Stable scaled coordinates and convex-combination inverse |
| Binomial PMF / LogPMF | Loader-style Stirling-error/deviance arrangement |
| Poisson PMF / LogPMF | Loader-style Stirling-error/deviance arrangement |
| Binomial CDF/SF | Direct regularized incomplete-beta identities |
| Poisson CDF/SF | Direct regularized incomplete-gamma identities |
| Binomial/Poisson inverse | Integer lower-bound search oriented to the smaller tail |
| Geometric CDF/SF | Guarded `Log1p` / `Expm1` closed forms |
| Negative Binomial | Loader log-mass plus direct regularized incomplete-beta tails |
| Hypergeometric | Shared stable log-mass components plus near-tail successive-ratio summation |
| Discrete Uniform | Closed forms, direct right-tail counts, corrected jump quantile, and factored moments |
| Predictable arithmetic failure | Guarded `Try` routines and `#NUM!` classification |

The algorithms are not presented as inventions of this repository. The contribution is their integration into a coherent, readable, reusable VBA architecture with consistent parameter validation, tail orientation, convergence behavior, diagnostics, and regression coverage.

---

# 🧮 Discrete numerical policy

Discrete distributions require an explicit integer, support, and kernel-domain policy.

## Count treatment

Worksheet count arguments are:

1. validated as finite numbers;
2. truncated toward zero;
3. required to satisfy the distribution-specific sign, ordering, and feasibility rules;
4. restricted to a domain where exact integer progress and the numerical kernels remain reliable.

Discrete Uniform has two deliberate differences:

- `LowerBound` and `UpperBound` are signed and are truncated toward zero before support validation;
- its CDF and survival accept any finite real threshold `X` and use `Floor(X)` because a discrete CDF is a step function over the real line.

The largest consecutively representable integer in IEEE-754 `Double` is:

```text
2^53 - 1 = 9,007,199,254,740,991
```

## Current supported domain

| Surface | Supported domain |
|---|---|
| Binomial PMF and moments | `Trials <= 2^53 - 1` |
| Binomial CDF, SF, inverse | `Trials <= 10,000,000` |
| Poisson PMF | `NumberEvents` and `Mean <= 2^53 - 1` |
| Poisson CDF and SF | `NumberEvents <= 20,000,000`; `Mean <= 10,000,000` |
| Poisson inverse | `Mean <= 10,000,000`; searched quantile capped at `20,000,000` |
| Geometric counts and returned quantiles | `<= 2^53 - 1` |
| Negative Binomial PMF and LogPMF | `NumberFailures + NumberSuccesses <= 2^53 - 1` |
| Negative Binomial CDF, SF, inverse | failure count / returned quantile `<= 20,000,000`; `NumberSuccesses <= 10,000,000` |
| Hypergeometric | `PopulationSize <= 100,000,000`; cumulative summation capped at `200,000` successive-ratio terms |
| Discrete Uniform | signed bounds in `[-(2^53 - 1), 2^53 - 1]`; inclusive support contains at most `2^53 - 1` integers |

These are **implementation contracts**, not mathematical restrictions on the underlying distributions.

The tighter cumulative and inverse limits align the public API with the iteration, summation, and exact-integer budgets of the current kernels. Inputs outside the documented range return `#NUM!` rather than entering an unbounded, non-progressing, or unsupported numerical path.

---

# 🛡️ Public numerical contract

Worksheet-facing functions return `Variant` so they can return either a `Double` or a worksheet error.

| Condition | Public result | Meaning |
|---|---|---|
| Valid finite calculation | `Double` | Numerical result |
| Invalid domain | `#NUM!` | Request lies outside the documented mathematical contract |
| Unsupported magnitude | `#NUM!` | Input exceeds the tested implementation domain |
| Predictable arithmetic overflow | `#NUM!` | Mathematical result is not representable as finite `Double` |
| Non-representable density pole | `#NUM!` | Density diverges at a support boundary |
| Iterative non-convergence | `#NUM!` | Kernel did not establish a converged result |
| Unexpected VBA runtime failure | `#VALUE!` | Unanticipated execution path |
| Mathematically valid exponential underflow | `0` | Correct floating-point limiting result |

What every public function returns on each kind of bad input (a value that is not a number, an infinity, a text, an empty cell, a probability outside 0 to 1) is stated once, in [docs/PUBLIC_API.md](docs/PUBLIC_API.md#what-a-function-returns-on-bad-input). That section is generated from a survey run in Excel and backed by a battery in the regression that covers every public function.

Most worksheet-facing functions also support:

```vba
Optional ByRef Status As String = ""
```

Example:

```vba
Dim Result As Variant
Dim Status As String

Result = K_STATS_Binomial_Cumulative(12#, 20#, 0.35, Status)

If IsError(Result) Then
    Debug.Print Status
End If
```

> [!NOTE]
> The optional `Status` argument is primarily useful to VBA callers. Worksheet formulas normally consume the returned number or worksheet error directly.

---

# 📐 Parameterization

| Distribution | Convention | Important note |
|---|---|---|
| Normal | Mean and standard deviation | `StdDev > 0` |
| Lognormal | Mean and standard deviation of `Log(X)` | Not arithmetic mean and standard deviation |
| Student t | Positive real degrees of freedom | Not restricted to integers |
| Chi-square | Positive real degrees of freedom | Not restricted to integers |
| F | Positive real numerator and denominator degrees of freedom | Both strictly positive |
| Gamma | Shape and **scale** | Scale, not rate |
| Beta | Positive `Alpha` and `Beta` shapes | Support is `[0,1]` |
| Exponential | **Rate** `Lambda` | Rate, not scale |
| Weibull | Shape and **scale** | Both strictly positive |
| Uniform | Lower and upper bounds | `LowerBound < UpperBound` |
| Binomial | Trials and success probability | Counts truncated toward zero; inverse requires `0 < p < 1` |
| Poisson | Mean/intensity `Lambda` | `Mean >= 0` |
| Geometric | Failures before first success | `0 < p <= 1`; support starts at zero |
| Negative Binomial | Failures before the required number of successes | `NumberSuccesses >= 1`; `0 < p <= 1` |
| Hypergeometric | Successes in sampling without replacement | Integer feasibility constraints are enforced |
| Discrete Uniform | Inclusive signed integer support | Bounds truncate toward zero; CDF/SF threshold may be any finite real number |

Unless a function documents otherwise, inverse cumulative functions require:

```text
0 < Probability < 1
```

Invalid probabilities and parameters are not silently clipped or repaired.

---

# ✅ Validation and numerical assurance

Trust in numerical software should come from visible evidence rather than broad adjectives.

This repository uses three complementary assurance mechanisms.

## 1. Deterministic VBA regression harness

Import:

```text
tests/M_STATS_PROBDIST_TEST.bas
```

Run the complete harness:

```vba
Test_STATS_PROBDIST_RunAll
```

Or run one layer independently:

```vba
Test_STATS_PROBDIST_RunCore
Test_STATS_PROBDIST_RunNormalFamily
Test_STATS_PROBDIST_RunTFamily
Test_STATS_PROBDIST_RunContinuous
Test_STATS_PROBDIST_RunDiscrete
```

The complete run executes suites in dependency order:

1. Core and reusable special functions
2. Normal and Lognormal family
3. Student t, Chi-square, and F family
4. Gamma, Beta, Exponential, Weibull, and Uniform family
5. Binomial, Poisson, Geometric, Negative Binomial, Hypergeometric, and Discrete Uniform family

The suite covers:

- independently prepared reference values;
- exact constants and support boundaries;
- density, mass, and log-mass identities;
- CDF/SF complement identities;
- direct-tail accuracy;
- inverse-CDF minimality and round-trips;
- direct inverse-survival round-trips;
- cross-distribution identities;
- stable moments;
- signed Discrete Uniform supports and real-threshold step behavior;
- full-range and extreme-parameter cases;
- valid underflow and guarded overflow;
- `#NUM!` versus `#VALUE!` classification;
- diagnostic status behavior;
- named regressions for previously identified defects.

A successful complete run reports:

```text
RESULT: ALL TESTS PASSED
```

---

## 2. Excel-driven regression workflow

The repository includes:

```text
.github/workflows/excel-vba-regression.yml
ci/Run-ExcelVbaTests.ps1
ci/Export-ExcelGrids.ps1
docs/EXCEL_VBA_CI.md
docs/EXCEL_CERTIFICATION.md
```

The workflow is designed for a self-hosted runner with:

```text
self-hosted
Windows
X64
excel
```

The PowerShell runner:

- creates an isolated temporary macro-enabled workbook;
- imports the current production and test modules;
- executes the regression suites through desktop Excel and COM;
- converts the VBA failure count into the process exit status;
- writes a machine-readable result log;
- closes Excel and releases COM resources.

A manual dispatch of the workflow can also export the accuracy grids unattended
after a green regression, in the same job. The inputs `export_main`,
`export_holdout`, `export_holdout_older`, `export_survival_boundary` and
`export_tchi_large_df` select the grids, `export_studies` names study grids
such as the `positive_ratio_subnormal` probe CSVs, and `main_mode` chooses a
full or a missing-only main-grid export. `ci/Export-ExcelGrids.ps1` runs the exporters and
uploads the grids as an artifact; the runner never writes to the repository.
`benchmark/apply_excel_export.py` then applies the downloaded artifact to the
exported commit, finalizes the certification record and binds the manifests.
[docs/EXCEL_CERTIFICATION.md](docs/EXCEL_CERTIFICATION.md#automated-fresh-export)
gives the procedure.

> [!IMPORTANT]
> GitHub-hosted Windows runners do not include desktop Excel. The workflow therefore requires an installed, activated, and appropriately configured self-hosted Windows runner.

> [!CAUTION]
> Untrusted fork code should not execute directly on a privileged self-hosted Excel runner. The workflow documentation describes the repository's trust and review model.

## 3. External accuracy contracts

The benchmark layer separates:

- **reference generation**;
- **VBA result export**;
- **error computation**;
- **regime-aware thresholds**;
- **generated summary reporting**.

The live generated summary is:

```text
benchmark/accuracy_summary.md
```

The summary records, by numerical regime:

- measured quantity;
- metric;
- contract threshold;
- worst observed error;
- evaluated points;
- verdict.

It is generated by `compute_errors.py` and uses decimal evaluation from the exported high/low representation rather than silently reducing all comparisons to another binary `Double`.

The main accuracy grid currently includes external contracts for all six discrete
families:

- Binomial;
- Poisson;
- Geometric;
- Negative Binomial;
- Hypergeometric;
- Discrete Uniform.

Every one of these contracts is `validated and frozen`: its threshold was measured
on the main grid and then confirmed on an independent holdout of fresh parameter
sets that were not used to set any threshold. Discrete Uniform was the last to
join — grid evidence in `f8ea15e`, contracts frozen in `72aaa92` (2026-07-23).

The strict analyzer blocks an active contract when matched observations are missing or a required evaluator is unavailable. A contract cannot pass on only a populated subset of its intended rows.

> [!IMPORTANT]
> Never infer universal accuracy from a small table. Accuracy claims apply only to the documented functions, regimes, points, metrics, and thresholds. Consult the benchmark files and exact commit used.
>
> The hosted accuracy gate checks committed observations; it does not execute Excel. Regenerate affected VBA observations whenever numerical source code changes.

---

# 📊 Interpreting accuracy results

A single “maximum error” number is usually misleading for probability software.

Different regions require different metrics:

| Region | Typical useful measure |
|---|---|
| Central probabilities | Absolute or relative output error |
| Small positive tails | Relative tail error |
| Near-one cumulative probabilities | Direct survival error rather than `1 - CDF` |
| Quantiles | Relative or absolute quantile error |
| Inverse validation | Reconstructed tail or CDF residual |
| Log-special functions | Absolute error in log space |
| Support boundaries | Exact behavior and error classification |

The project therefore uses **regime-aware contracts** rather than one tolerance for every input.

Each contract in [`benchmark/accuracy_summary.md`](benchmark/accuracy_summary.md)
carries one of five verdicts:

| Verdict | Meaning |
|---|---|
| ✅ **PASS** | the implementation meets the stated contract |
| ❌ **FAIL** | the measured error exceeds the contract |
| ⚠️ **KNOWN LIMITATION** | a documented numerical defect or boundary |
| 🧪 **CHARACTERIZATION ONLY** | measured behavior, not used as a pass/fail claim |
| ⏳ **PENDING** | an active contract that is not fully evaluated |

`PENDING` blocks the gate exactly as `FAIL` does. An active contract that cannot
be evaluated — because an observation is missing or a reference helper is
unavailable — is never allowed to pass quietly.

Examples of questions the benchmark framework is intended to answer:

- Does a direct survival function preserve a tail that subtraction from one erases?
- Does an inverse return an accurate quantile even when the reconstructed probability is extremely steep?
- Does a balanced Beta case require a different tolerance from a severely unbalanced case?
- Does a large-parameter PMF remain accurate near its mode?
- Is a result a failure, a documented limitation, or only a characterization study?

---

# 📘 User manual

The user manual for v1.0.1 is in
[`docs/user-manual/v1.0.1/`](docs/user-manual/v1.0.1/): installation, calling
conventions, every distribution with its parameters, the error convention,
worked examples, the numerical limitations, the demo workbook and the changes
since v1.0.0. Its PDF, `VBA-Probability-Distributions-User-Manual-v1.0.1.pdf`,
is attached to the
[v1.0.1 release](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/tag/v1.0.1).
The v1.0.0 manual stays unchanged in
[`docs/user-manual/v1.0.0/`](docs/user-manual/v1.0.0/).

The demo workbook, `Probability-Distributions-Demo.xlsm`, is also attached to
the release; [examples/demo/README.md](examples/demo/README.md#download) says
how to verify it. The library itself is the six modules in
[`src/modules/`](src/modules/) (not the `src/workbook/` folder, which holds the
template the demo workbook is built from); import them as
[INSTALLATION.md](INSTALLATION.md) describes.

> [!CAUTION]
> Review source code before enabling macros. Use a reviewed repository version or tagged release and follow your organization's macro-security policy.

---

# 📁 Repository structure

The selected tree below shows the top-level folders and the key files only.
[`benchmark/README.md`](benchmark/README.md) describes the evidence tooling and
the numerical studies, and [`tools/README.md`](tools/README.md) the static
repository checks.

```text
VBA-PROBABILITY-DISTRIBUTIONS/
├─ .github/
│  ├─ ISSUE_TEMPLATE/            # issue forms
│  ├─ scripts/                   # release bundle, release certification, label sync and drift
│  ├─ workflows/                 # static checks, accuracy gate, Excel regression, release and others
│  ├─ excel-evidence-policy.json # modules and assertion count the Excel record must match
│  ├─ labels.json                # issue label manifest
│  └─ PULL_REQUEST_TEMPLATE.md
├─ assets/                       # images and website assets
├─ benchmark/                    # accuracy evidence, contracts and numerical studies
│  ├─ holdout/                   # independent validation sample
│  ├─ excel_comparison/          # measured comparison with Excel's native functions
│  ├─ accuracy_contracts.csv
│  ├─ accuracy_summary.md        # generated contract verdicts
│  ├─ compute_errors.py          # strict accuracy gate
│  ├─ excel_regression_record.json
│  ├─ observation_manifest.json
│  ├─ probability_accuracy_grid.csv
│  ├─ release_readiness.json     # release blockers register (all resolved for v1.0.1)
│  ├─ render_readme_assurance.py # generates this README's assurance block
│  └─ README.md
├─ ci/
│  ├─ Run-ExcelVbaTests.ps1      # Excel regression runner
│  └─ Export-ExcelGrids.ps1      # unattended grid export
├─ docs/
│  ├─ methodology/               # how references, contracts, evidence and studies work
│  ├─ repo_governance/           # settings baseline, issue labels, distribution review
│  ├─ EXCEL_CERTIFICATION.md
│  ├─ EXCEL_VBA_CI.md
│  ├─ PUBLIC_API.md
│  ├─ PUBLIC_API.txt             # frozen K_STATS_* API inventory
│  └─ VERIFICATION_DEPTH.md
├─ examples/
│  └─ demo/                      # demo workbook documentation and references
├─ lab/                          # Probability Lab, browser development preview
├─ src/
│  ├─ modules/                   # the six production modules
│  └─ workbook/                  # Explorer workbook: template, Ribbon, workbook modules
├─ tests/
│  ├─ M_STATS_PROBDIST_TEST.bas  # VBA regression harness
│  └─ test_*.py                  # Python tests of the repository tooling
├─ tools/                        # static repository checks and VBA synchronization
│  ├─ run_static_checks.py
│  ├─ Sync-PROBDIST-VBA.ps1      # import the VBA source into a workbook (also .cmd)
│  └─ README.md
├─ index.html                    # project website
├─ CHANGELOG.md
├─ CODE_OF_CONDUCT.md
├─ CONTRIBUTING.md
├─ INSTALLATION.md
├─ LICENSE
├─ README.md
├─ RELEASING.md
├─ SECURITY.md
└─ VERSION
```

The Wiki is maintained separately through the repository's Wiki interface.

---

# 📚 Documentation map

| Documentation | Purpose |
|---|---|
| [Installation](INSTALLATION.md) | Import and environment requirements |
| [Demo workbook](examples/demo/README.md) | Download, verification and build of the demo workbook |
| [Probability Lab](lab/README.md) | Browser development preview |
| [Contributing](CONTRIBUTING.md) | Workflow, source rules and evidence requirements |
| [Changelog](CHANGELOG.md) | Unreleased and released changes |
| [Security policy](SECURITY.md) | Private vulnerability reporting and supported versions |
| [Release guide](RELEASING.md) | Candidate, certification and packaging requirements |
| [Repository settings](docs/repo_governance/SETTINGS.md) | Settings, security features and rulesets baseline |
| [Issue labels](docs/repo_governance/ISSUE_LABELS.md) | Label catalogue and how labels are used |
| [Distribution review](docs/repo_governance/DISTRIBUTION.md) | Pre-release distribution and secret-scan checklist |
| [Static checks](tools/README.md) | Excel-free repository checks |
| [Excel certification](docs/EXCEL_CERTIFICATION.md) | Exact-source runtime and grid-export evidence |
| [Provenance](benchmark/PROVENANCE.md) | Source/grid binding and fresh-export procedure |
| [Methodology guide](docs/methodology/README.md) | How references, accuracy contracts, evidence and studies work, in one page |
| [Index of the studies](benchmark/STUDIES.md) | Issue, scope, status and result of every numerical study |
| [Verification depth](docs/VERIFICATION_DEPTH.md) | Required controls and negative proofs |
| [Numerical research](docs/research/README.md) | Annotated bibliography, evaluation methodology and research-to-issue map |
| [Public API](docs/PUBLIC_API.md) | The map from Excel's functions, what a function returns on bad input, the compatibility manifest and its drift checks |
| [Wiki Home](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki) | Documentation index |
| [Getting Started](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Getting-Started) | Installation and first calls |
| [Architecture](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Architecture) | Layers, boundaries, and dependencies |
| [Module Reference](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Module-Reference) | Technical guide to source modules |
| [API Reference](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/API-Reference) | Worksheet-facing surface |
| [Normal and Lognormal](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Normal-and-Lognormal-Family) | Gaussian-family behavior |
| [Student t, Chi-square, and F](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/StudentT-ChiSquare-and-F-Family) | Classical test-statistic family |
| [Continuous Distributions](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Continuous-Distributions) | Gamma, Beta, Exponential, Weibull, Uniform |
| [Discrete Distributions](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Discrete-Distributions) | Binomial, Poisson, Geometric, Negative Binomial, Hypergeometric, and Discrete Uniform |
| [Special Functions and Kernels](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Special-Functions-and-Numerical-Kernels) | Internal beta/gamma, combinatorial, and elementary numerical engine |
| [Numerical Accuracy and Design](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Numerical-Accuracy-and-Design) | Algorithms, stability, supported domains, and provenance |
| [Benchmarking and Accuracy Contracts](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Benchmarking-and-Accuracy-Contracts) | Reproducible mpmath/VBA benchmark pipeline and dedicated numerical studies |
| [Repository Structure](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Repository-Structure) | Exact source, benchmark, CI, evidence, and documentation layout |
| [Error Handling and Diagnostics](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Error-Handling-and-Diagnostics) | Public failure contract |
| [Testing and Regression Harness](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Testing-and-Regression-Harness) | Test structure and release checks |
| [Excel VBA CI](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Excel-VBA-CI) | Self-hosted Windows/Excel regression workflow and security model |
| [Accuracy Summary](benchmark/accuracy_summary.md) | Generated regime-aware accuracy verdicts |
| [Troubleshooting](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Troubleshooting) | Common integration issues |

> [!NOTE]
> The Wiki should be updated alongside the README when a new module or public distribution family is released.

---

# 🔧 Source-code style

The source follows a deliberately structured VBA house style:

- `Option Explicit`;
- `Option Private Module` for internal numerical layers;
- section banners;
- structured procedure headers;
- comments above related executable statements;
- inline comments reserved primarily for declarations;
- explicit initialization, validation, compute, success, numeric-failure, and runtime-error sections;
- no modal UI from numerical UDFs;
- clear separation between public wrappers and reusable kernels;
- permanent regression tests for corrected numerical defects.

Procedure headers use relevant fields such as:

```text
PURPOSE
WHY
WORKSHEET EQUIVALENT
INPUTS
RETURNS
BEHAVIOR
NUMERICAL METHOD
ERROR POLICY
DEPENDENCIES
CALLED FROM
NOTES
UPDATED
```

Read [CONTRIBUTING.md](CONTRIBUTING.md) before submitting source changes.

---

<a id="why-not-worksheetfunction"></a>

# 🆚 Why not `WorksheetFunction`?

`Application.WorksheetFunction` is useful and appropriate for many automation tasks. This project addresses a different requirement: a **composable numerical library inside VBA**.

| Requirement | WorksheetFunction approach | Native library approach |
|---|---|---|
| Reuse incomplete-beta or incomplete-gamma kernels | Not exposed | Available internally |
| Control tail orientation | Limited | Explicit |
| Classify non-convergence | Hidden | Explicit |
| Add project-specific diagnostics | Limited | Built in |
| Maintain one validation policy | Caller-dependent | Centralized |
| Avoid worksheet-function marshalling | No | Yes |
| Inspect and modify algorithms | No | Yes |
| Create higher-level numerical functions | Wrapper composition | Kernel composition |
| Maintain independent validation logic | Difficult | Natural |
| Teach numerical implementation | Black box | Inspectable |

The purpose is not to claim that Excel's native functions are unsuitable. It is to provide an independent, transparent, reusable VBA numerical stack for users who need that level of control.

---

# 🎓 Example applications

<details>
<summary><strong>📉 Market and credit risk</strong></summary>

- Normal and Student t tail probabilities;
- quantile transformations for simulation;
- F and Chi-square diagnostics;
- Gamma and Beta priors or severity models;
- Binomial default-count models;
- Poisson and Negative Binomial event-frequency models;
- Hypergeometric finite-population sampling controls;
- model-validation comparisons against Excel, Python, R, or vendor systems.

</details>

<details>
<summary><strong>🏦 Treasury and capital markets</strong></summary>

- Monte Carlo shocks through inverse distributions;
- tail-sensitive control calculations;
- reusable probability functions inside valuation or risk workbooks;
- transparent numerical components for governed spreadsheet models;
- independent UAT and reconciliation calculations.

</details>

<details>
<summary><strong>⚙️ Actuarial and reliability modelling</strong></summary>

- Weibull lifetime and failure-time models;
- Gamma severity and waiting-time models;
- Poisson and Negative Binomial event-frequency models;
- Geometric waiting-count models;
- Hypergeometric finite-population models;
- Discrete Uniform integer scenario generation;
- Beta bounded-risk and probability models;
- Exponential reliability and survival calculations.

</details>

<details>
<summary><strong>🎓 Teaching and numerical demonstrations</strong></summary>

- compare stable and unstable formulations;
- inspect special-function transformations;
- demonstrate why direct survival functions matter;
- explore inverse-CDF methods and parameterization;
- compare continuous and discrete models;
- teach explicit numerical error contracts in an accessible language.

</details>

<details>
<summary><strong>🧪 Model validation and audit</strong></summary>

- independent calculation engines;
- documented parameter and support conventions;
- reproducible reference cases;
- explicit worksheet-error behavior;
- control totals and reconciliation workbooks;
- transparent investigation of tail discrepancies.

</details>

---

# 🔍 Scope and validation boundary

This project is designed to make numerical behavior inspectable and testable, but it is not an independently certified numerical package.

Its scope is deliberately **univariate probability distributions and their scalar numerical kernels**. Matrix and vector algebra, decompositions, linear solvers, eigenvalue routines, covariance-matrix infrastructure, and multivariate distributions are reserved for a separate future project using the `K_MAT_*` namespace. The probability library remains independently deployable and does not depend on that project.

## Appropriate use cases

The library is particularly suited to:

- moderate-volume Excel calculations;
- teaching and methodological demonstrations;
- model-validation workpapers;
- transparent control implementations;
- environments where external runtimes cannot be installed;
- reusable numerical infrastructure inside VBA projects.

## It is not intended to replace

- high-performance compiled Monte Carlo engines;
- BLAS/LAPACK linear algebra;
- arbitrary-precision libraries;
- industrial optimization platforms;
- complete statistical ecosystems;
- independently certified regulatory or safety-critical software.

## Current boundaries

- floating-point behavior remains subject to IEEE-754 `Double`;
- Gamma, Chi-square and Poisson probabilities take about 0.006 to 0.09 ms per call in the measured Excel run, for shapes from 0.0001 to 10,000, and are held to 1E-13 relative. Three cases still use double-double arithmetic: an upper tail below `X = Shape + 1` when the lower tail exceeds 0.9 and results below 1E-290, at 5 to 160 ms per call in that run, and the inverses for shapes below 0.01 whose unit-scale quantile is above `exp(-40)`, at up to a second in an earlier run; a smaller quantile is formed in log space in about 0.01 ms (#14). Shapes above 1E15 use it too. A Gamma or Chi-square inverse takes 0.01 to 0.4 ms up to shape 100, 30 ms at shape 0.01 and probability 0.9, where nine of its evaluations fall to double-double arithmetic, and about 6 ms at shape 10,000, where the solver takes some fifty iterations (#415). Timing is host-dependent, and an earlier run gave figures up to ten times higher; see the [profile](benchmark/gamma_call_profile/README.md) and the [earlier measurements and their exceptions](benchmark/gamma_route_study/HOLDOUT_ROUTE_RESULT.md);
- a Beta or F inverse takes about 0.03 to 0.12 ms per call in the measured Excel run where the member of the pair `(x, 1 - x)` it solves for settles below the mean of its distribution, which is what it took before the pair reconstruction of #35. Where it settles at or above the mean, as it does for an F inverse with degrees of freedom far apart, it still uses pair arithmetic and takes 0.4 to 6 ms, 2 to 3 times faster than v1.0.0. See the [measurements](benchmark/f_inverse_large_df_study/cost/RESULT.md);
- the [limitation register](benchmark/numerical_limitations.csv) records what is measured and not removed; two regimes it listed as open for v1.0.0 are resolved in v1.0.1: the Beta and F inverses for a probability at most 2^-54 from zero or one whose quantile is beyond 1/2 (#361), and the Student-t tail below df = 1E5 (#365);
- every accuracy claim is limited to the documented numerical regime;
- external benchmark coverage is broader for some families than others;
- a self-hosted Excel runner must be online and correctly configured for CI execution;
- users remain responsible for independent validation in their intended application;
- the exact release tag or commit SHA should be recorded whenever reproducibility matters.

This explicit boundary is a feature. Numerical software is trustworthy when its assumptions, limits, and verification process are visible.

---

# 🧭 Roadmap

## Numerical assurance

**Delivered:**

- ✅ regime-aware validation across the complete discrete surface;
- ✅ exported observations bound to the source revision and module hashes
  (`benchmark/observation_manifest.json`, SHA-256 per `.bas`);
- ✅ direct comparison artifacts against 50-digit references, and a measured
  head-to-head comparison against Excel's native functions
  (`benchmark/excel_comparison/`);
- ✅ machine-readable accuracy and regression artifacts, regenerated and
  diff-checked in CI;
- ✅ the independent holdout grid under the same source-provenance binding as
  the main grid (`benchmark/holdout/holdout_manifest.json`);
- ✅ a frozen public API inventory with a drift gate (`docs/PUBLIC_API.txt`,
  `benchmark/check_public_api.py`);
- ✅ module-name uniqueness and other exported-module source rules in
  **Static checks** (`tools/check_vba_source.py`).

**Planned:**

- publish repeatable performance benchmarks with recorded environments;
- reduce the cost of the incomplete beta and Student t routes that carry pairs
  of Doubles, and of the ordinary Student t calls that #626 slowed (#634);
- add API/documentation consistency checks beyond the current source-claim
  checker;
- check automatically that every regression test section is registered with
  the test runner.

## Probability-library expansion

Potential future work inside this repository includes:

- `M_STATS_RNG_CORE` for explicit, reproducible random-number streams;
- `M_STATS_PROBDIST_RANDOM` for distribution-specific random variates;
- `M_STATS_PROBDIST_ARRAY` for range, array, and Excel 365 spill-oriented wrappers;
- additional interval-probability helpers;
- direct inverse-survival functions where they provide material numerical value;
- parameter-estimation and goodness-of-fit utilities where they can be supported by clear numerical contracts;
- reusable numerical-testing infrastructure;
- compiled acceleration paths while preserving the pure-VBA reference implementation.

Random generation and array wrappers should remain separate from the deterministic scalar distribution modules and should reuse, rather than duplicate, the existing probability kernels.

## Separate linear-algebra project

A separate project using the `K_MAT_*` namespace is the intended home for:

- vectors and matrices;
- matrix products and transformations;
- decompositions;
- linear-system solvers;
- eigenvalue methods;
- condition diagnostics;
- covariance-matrix infrastructure;
- any future multivariate probability layer that depends on matrix numerics.

Multivariate distributions are therefore intentionally **out of scope for this repository**.

The roadmap is directional rather than contractual. Numerical coherence and regression coverage take priority over headline feature counts.

---

# 🤝 Contributing

Contributions are welcome, particularly:

- reproducible numerical defects;
- accuracy improvements supported by independent references;
- new distributions and moments;
- direct-tail or interval functions;
- extreme-parameter regression cases;
- benchmark-contract extensions;
- documentation corrections;
- performance improvements that preserve numerical behavior.

Before opening a non-trivial pull request:

1. read [CONTRIBUTING.md](CONTRIBUTING.md);
2. open an issue to discuss scope;
3. state the numerical method and independent reference;
4. document the supported domain;
5. add or update regression tests;
6. add or update external benchmark cases where applicable;
7. compile the VBA project;
8. run the complete test harness;
9. re-export edited modules from the VBE;
10. update the affected Wiki pages and README sections.

Also read:

- [Code of Conduct](CODE_OF_CONDUCT.md)
- [Security Policy](SECURITY.md)

---

# ✅ Release checklist

The release procedure and its checklist are in [RELEASING.md](RELEASING.md):
candidate freeze, static gates, exact-SHA Excel certification, evidence binding,
the registered blockers in `benchmark/release_readiness.json`, packaging and
tagging. It is not repeated here, so that one copy stays current.

> [!IMPORTANT]
> A green regression result is necessary but not sufficient. Numerical changes should also be checked against an independent high-precision or professionally established reference.

---

# ❓ FAQ

<details>
<summary><strong>Does this library call Excel's statistical worksheet functions internally?</strong></summary>

No. The distribution algorithms and special-function kernels are implemented in VBA.

</details>

<details>
<summary><strong>Does it require an add-in or installer?</strong></summary>

No. Import the `.bas` modules into a workbook or VBA project, compile, and use them directly.

</details>

<details>
<summary><strong>Does it work in 64-bit Office?</strong></summary>

Yes. The numerical modules do not depend on 32-bit-only API declarations.

</details>

<details>
<summary><strong>Why do public functions return Variant?</strong></summary>

Worksheet-facing functions return `Variant` so they can return either a valid `Double` or a worksheet error such as `#NUM!` or `#VALUE!`.

</details>

<details>
<summary><strong>Why is there an optional Status argument?</strong></summary>

The `Status` argument allows VBA callers to receive a detailed diagnostic message while the worksheet-facing return value remains a standard number or `CVErr`.

</details>

<details>
<summary><strong>Why are upper tails exposed as separate functions?</strong></summary>

Because `1 - CDF` can lose every significant digit when the CDF rounds to one. A direct survival function preserves the small upper tail.

</details>

<details>
<summary><strong>Why does the Normal family expose inverse survival?</strong></summary>

Because `InverseCDF(1 - q)` fails when a very small `q` is lost in subtraction from one. The inverse-survival functions invert the upper-tail probability directly.

</details>

<details>
<summary><strong>How is the Geometric distribution parameterized?</strong></summary>

It counts failures before the first success. Its support starts at zero and its mass is:

```text
P(X = k) = p(1-p)^k
```

</details>

<details>
<summary><strong>Why are there explicit limits for large Binomial and Poisson inputs?</strong></summary>

A mathematically valid parameter is not automatically within the reliable operating range of a particular incomplete-beta or incomplete-gamma implementation. Explicit limits prevent non-progress, misleading non-convergence, and unsupported accuracy claims.

</details>

<details>
<summary><strong>Why not store discrete counts as Long?</strong></summary>

VBA `Long` is limited to approximately 2.1 billion. Worksheet functions accept numeric cells as `Double`, and some discrete PMF and moment calculations can safely support larger exact integers. The module therefore uses `Double` with an explicit exact-integer policy and tighter kernel-specific limits.

</details>

<details>
<summary><strong>How is the Negative Binomial distribution parameterized?</strong></summary>

It counts failures before the `NumberSuccesses`-th success. `NumberSuccesses` must be an integer count of at least one, and `ProbSuccess` must lie in `(0,1]`.

</details>

<details>
<summary><strong>How is the Hypergeometric distribution parameterized?</strong></summary>

It models successes in a sample drawn without replacement from a finite population. Sample size, population successes, population size, and the evaluated sample-success count are validated as integer counts after truncation toward zero.

</details>

<details>
<summary><strong>How does the Discrete Uniform distribution treat bounds and non-integer X?</strong></summary>

The signed support bounds are truncated toward zero and are inclusive. PMF returns zero for a finite non-integer `X`. CDF and survival accept real thresholds and use floor-based step behavior, including correctly for negative values.

</details>

<details>
<summary><strong>Are multivariate distributions planned for this repository?</strong></summary>

No. Matrix numerics and multivariate distributions are intentionally reserved for a separate future project using the `K_MAT_*` namespace.

</details>

<details>
<summary><strong>Does GitHub Actions run Excel automatically?</strong></summary>

The repository includes a workflow and PowerShell runner, but actual execution requires an online self-hosted Windows machine with desktop Excel installed, activated, and configured.

</details>

<details>
<summary><strong>Are the benchmark results universal error guarantees?</strong></summary>

No. They are measured contracts for documented functions, regimes, points, metrics, and thresholds. Always inspect the benchmark artifacts and exact commit used.

</details>

<details>
<summary><strong>Are degrees of freedom restricted to integers?</strong></summary>

No. Student t, Chi-square, and F degrees of freedom are accepted as positive real values within the documented numerical domain.

</details>

<details>
<summary><strong>Is this a replacement for SciPy, R, MATLAB, or Boost.Math?</strong></summary>

No. Those ecosystems offer much broader functionality, compiled performance, and extensive independent validation. This repository provides a focused native-VBA probability engine for Excel-based applications. On the 29 tail-heavy cases of the demo workbook it is level with SciPy on most and a digit or two ahead on a few deep tails, and behind on two; see [And against SciPy, on the same cases](#and-against-scipy-on-the-same-cases).

</details>

---

# 📜 Citation

For teaching material, research notes, model documentation, or internal methodology references, a suggested citation is:

```text
Penza, D. VBA Probability Distributions:
A native numerical probability-distribution library for Excel VBA.
GitHub repository:
https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS
```

When reproducibility matters, cite the release tag or full commit SHA used.

---

# 📄 License

Released under the [Mozilla Public License 2.0](LICENSE) (MPL-2.0). Copyright © 2026 Daniele Penza.

MPL 2.0 is a file-level copyleft license. You may use the library in any workbook, add-in or larger work, including proprietary and commercial ones, provided you comply with MPL 2.0 for the covered code. If you distribute a modified covered file, its source must remain available under MPL 2.0. A new file containing copied or adapted MPL-covered code is also covered; independently written files containing no MPL-covered code may use other terms. See [MPL 2.0 §§1.10 and 3.1–3.3](https://www.mozilla.org/en-US/MPL/2.0/).

The licence applies to every file in this repository, including the VBA modules, which do not carry individual headers. This section is the Exhibit A notice for all of them:

> This Source Code Form is subject to the terms of the Mozilla Public License, v. 2.0. If a copy of the MPL was not distributed with this file, You can obtain one at https://mozilla.org/MPL/2.0/.

Earlier revisions of this repository were published under the MIT License. Copies obtained under those terms keep them.

You may use, modify, and distribute the software subject to the terms of the license. Numerical software should always be independently validated for its intended use, especially in regulated, financial, actuarial, engineering, or safety-critical contexts.

---

# 👤 Maintainer

<div align="center">

### Daniele Penza

[![GitHub](https://img.shields.io/badge/GitHub-danielep71-181717?style=for-the-badge&logo=github)](https://github.com/danielep71)
[![Repository](https://img.shields.io/badge/Repository-VBA_PROBABILITY_DISTRIBUTIONS-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS)

<br>

**Built for transparent numerical work in the environment where millions of professional models already live: Excel.**

<br>

If this project is useful, consider starring the repository, opening a usage issue, reporting a reproducible numerical case, or contributing an independently validated improvement.

</div>
