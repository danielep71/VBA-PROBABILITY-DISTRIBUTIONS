# How parameters change a distribution

![Six small multiples, one parameter varied at a time with three values each. Normal Mean shifts the curve. Normal StdDev widens it and lowers the peak. Student t DegreesFreedom thins the tails as it grows and approaches the Normal. Gamma Shape moves the curve from an exponential shape to a nearly symmetric hump. Gamma ScaleParam stretches the horizontal axis without changing the shape. Poisson Mean shifts and spreads the probability mass. A table summarises each effect.](../../assets/parameter-effects.png)

[Editable SVG](../../assets/parameter-effects.svg) · [PNG](../../assets/parameter-effects.png) · [Probability functions](probability-functions.md) · [Public API](../PUBLIC_API.txt)

**Illustration, not evidence.** The curves are binary64 arithmetic in Python,
checked against an 80-digit mpmath reference. They are **not** a VBA or Excel
run and do not certify the accuracy of any function. For measured results see
the [accuracy contracts](../../benchmark/accuracy_contracts.csv).

## Accessible explanation

Each panel varies **one** parameter over three values and keeps the others
fixed, as stated in the panel. Parameter names are the public API names.

| Panel | Function | Fixed | Values | What changes |
| --- | --- | --- | --- | --- |
| Normal · Mean | `K_STATS_Normal_Density` | StdDev = 1 | −2, 0, 2 | Location: the curve shifts, its shape does not. |
| Normal · StdDev | `K_STATS_Normal_Density` | Mean = 0 | 0.5, 1, 2 | Dispersion: peak height 0.798, 0.399, 0.199; area stays 1. |
| Student t · DegreesFreedom | `K_STATS_StudentT_Density` | none | 1, 3, 30 | Tails: heavier for small values (1 is the Cauchy case); 30 is close to Normal(0, 1), drawn dashed. |
| Gamma · Shape | `K_STATS_Gamma_Density` | ScaleParam = 1 | 1, 2, 5 | Skewness 2/√Shape: strongly right-skewed at 1, nearly symmetric by 5. |
| Gamma · ScaleParam | `K_STATS_Gamma_Density` | Shape = 2 | 0.5, 1, 2 | Scale: stretches x, the mean is Shape × ScaleParam; shape unchanged. |
| Poisson · Mean | `K_STATS_Poisson_PMF` | k on the x axis | 1, 4, 10 | Location and spread: mean and variance both equal Mean; skewness 1/√Mean. |

**Scale versus rate.** Gamma uses `ScaleParam`, a scale. The Exponential
functions use `Lambda`, a **rate**: the Exponential with rate Lambda is the Gamma
with Shape = 1 and ScaleParam = 1 / Lambda (the Shape = 1 curve in the Gamma
panel is the Exponential with Lambda = 1).

**Density versus probability.** Continuous panels plot a density: a height, not a
probability; probabilities are areas. The Poisson panel plots probabilities
P(X = k) at integer k, drawn as bars.

**Not every family has every parameter.** Student t has no Mean or StdDev
(location and scale are not parameters of `K_STATS_StudentT_Density`); Poisson
has no scale. The figure does not imply otherwise.

## Worksheet mapping

```excel
=K_STATS_Normal_Density(1, 0, 2)
=K_STATS_StudentT_Density(1, 3)
=K_STATS_Gamma_Density(2, 2, 1)
=K_STATS_Poisson_PMF(4, 4)
```

Exact signatures and availability per family: [PUBLIC_API.txt](../PUBLIC_API.txt).
The demo workbook's Parameter Effects sheet is the interactive counterpart; this
figure is the short explanation.

## Reproduce and verify

The [generator](generate_parameter_effects.py) writes the editable SVG (text and
vector paths; no image model) and the matching PNG from the same source. From
the repository root in a disposable Python environment:

```sh
python -m pip install CairoSVG==2.8.2 mpmath==1.3.0
python docs/visuals/generate_parameter_effects.py --png --verify-reference
python docs/visuals/generate_parameter_effects.py --check --png --verify-reference
```

`--verify-reference` recomputes with mpmath 1.3.0 at 80 digits all 3672 plotted
points of the 18 curves (relative tolerance 1e-12), checks that every density
integrates to 1 and every Poisson mass sums to 1 (tolerance 1e-15), and checks
the numbers quoted in the table. A failure stops generation with a nonzero exit.
The four function names and the varied parameter names are checked against the
API manifest.

The SVG is 1200 × 1320 and the PNG is rendered at 2400 × 2640 with CairoSVG
2.8.2, system Cairo and DejaVu Sans on Linux. `--check --png` requires byte
identity in that environment; other font or Cairo versions can rasterize text
differently. Without optional dependencies, `--check` verifies the SVG and the
API mapping.

Provenance: original project-authored layout and prose, standard textbook
formulas, synthetic parameter values. No external artwork or data. API
inspection baseline: `release/1.0.1` at `817ffb2`.

## Integration and reuse

- **README:** link in the worksheet section, after the tail-aware figure.
- **Wiki:** candidate for the Normal and Lognormal, Student t, Chi-square and F,
  Continuous and Discrete family pages.
- **User manual and demo worksheets:** candidate for the v1.0.1 manual update
  (#264) and the Parameters sheet of the demo workbook (#262); this figure does
  not itself change either.
