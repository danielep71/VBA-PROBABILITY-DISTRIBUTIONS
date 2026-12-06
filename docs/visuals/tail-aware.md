# Why tail-aware functions matter

![Relative error of 1 − F(z) and of direct Survival for the Standard Normal upper tail, z from 0 to 40, against an 80-digit reference. 1 − F(z) loses accuracy as z grows and rounds to zero at z = 8.3; direct Survival stays below 2e-13 up to z = 37, loses digits in the subnormal range from about z = 37.5 and is zero from z = 38.5. A table gives four worked values and a panel shows a Poisson log-probability that stays representable when the probability underflows.](../../assets/tail-aware.png)

[Editable SVG](../../assets/tail-aware.svg) · [PNG](../../assets/tail-aware.png) · [Probability functions](probability-functions.md) · [Public API](../PUBLIC_API.txt)

**Illustration, not evidence.** The curves are binary64 arithmetic in Python
(`math.erfc`) compared with an 80-digit mpmath reference. They show the effect
of subtracting from one; they are **not** a VBA or Excel run, and they do not
certify the accuracy of any function. For measured results see the
[accuracy contracts](../../benchmark/accuracy_contracts.csv) and
[known numerical limitations](../../benchmark/numerical_limitations.csv).

## Accessible explanation

Z is Standard Normal. The upper tail is S(z) = P(Z > z). It can be computed two
ways:

- **1 − F(z):** compute the cumulative probability F(z), round it to a Double,
  subtract it from 1. F(z) is stored with an absolute error near 1e-16, and that
  error is divided by the tail, so the relative error grows as the tail shrinks.
  At z = 6 the relative error is 5.6e-8, at z = 8 it is 7% and at z = 8.3 the
  result is exactly 0 although the tail is 5.2e-17. This is **cancellation**,
  and a Double could hold the right answer.
- **Direct Survival:** compute the tail itself, as `K_STATS_NormalStandard_Survival`
  is meant to be used. In the Python illustration (`math.erfc`) the relative
  error stays below 2e-13 up to z = 37 (verified). Beyond that, the result enters
  the subnormal range, where a Double keeps fewer digits (3.1e-9 at z = 38, about
  5% at z = 38.4), and it is 0 from z = 38.5. The library's own measured
  accuracy is in the contracts above.

| z | S(z), 80-digit reference | 1 − F(z) (relative error) | direct S(z) (relative error) | Reading |
| --- | --- | --- | --- | --- |
| 6 | 9.866e-10 | 9.866e-10 (5.6e-8) | 9.866e-10 (3.1e-15) | cancellation |
| 8 | 6.221e-16 | 6.661e-16 (0.071) | 6.221e-16 (5.7e-15) | cancellation |
| 10 | 7.620e-24 | 0 (1) | 7.620e-24 (8.8e-15) | rounds to zero |
| 40 | 3.66e-350 | 0 | 0 | true underflow |

**Cancellation is not underflow.** At z = 10 the true tail, 7.6e-24, is an
ordinary Double: only the subtraction lost it. At z = 40 the true tail is below
the smallest positive Double (4.9e-324), so every formula returns 0. That is a
**representability limit**, not a rounding defect, and the direct route has it
too. Direct evaluation also carries a finite relative error, small in the verified
range and growing in the subnormal range just before the underflow.

## Log space

For discrete families the library provides `LogPMF` functions. They return the
natural logarithm of the probability mass, which stays representable when the
mass itself underflows. The figure's example is Poisson with mean 1 at
k = 200:

| Call | Result |
| --- | --- |
| true P(X = 200) | 4.66e-376, below the Double range |
| `exp(-1) * 1**200 / 200!` in binary64 | 0 |
| `=K_STATS_Poisson_LogPMF(200, 1)` | −864.2320 |

The released API has **no log-survival** function, so a log-space reading is
shown for the mass only. The log-space values are not a way around the limits
of the direct tail.

## Worksheet and VBA mapping

| Quantity | Direct | Avoid for small tails |
| --- | --- | --- |
| Standard Normal upper tail | `=K_STATS_NormalStandard_Survival(z)` | `=1-K_STATS_NormalStandard_Cumulative(z)` |
| Poisson log-mass | `=K_STATS_Poisson_LogPMF(k, mean)` | `=LN(PMF)` once the mass underflows |

Exact signatures and availability per family are in
[PUBLIC_API.txt](../PUBLIC_API.txt). The Distribution Explorer's Tails sheet
shows the same contrast for 13 scenarios, measured in Excel; this figure is the
short explanation, that sheet is the measurement.

## Reproduce and verify

The [generator](generate_tail_aware.py) writes the editable SVG (text and vector
paths; no image model) and the matching PNG from the same source. From the
repository root in a disposable Python environment:

```sh
python -m pip install CairoSVG==2.8.2 mpmath==1.3.0
python docs/visuals/generate_tail_aware.py --png --verify-reference
python docs/visuals/generate_tail_aware.py --check --png --verify-reference
```

`--verify-reference` recomputes with mpmath 1.3.0 at 80 digits: all 401 plotted
thresholds (z = 0 to 40 in steps of 0.1), the four table rows, the worst direct
error for z ≤ 37 (below 2e-13; measured 1.8e-13), the subnormal-range
annotation (z = 38 to 38.5), the Poisson `LogPMF` (tolerance 1e-10)
and the two underflow annotations. A failure stops generation with a nonzero
exit. The three public function names are checked against the API manifest.

The SVG is 1200 × 1130 and the PNG is rendered at 2400 × 2260 with CairoSVG
2.8.2, system Cairo and DejaVu Sans on Linux. `--check --png` requires byte
identity in that environment; other font or Cairo versions can rasterize text
differently. Without optional dependencies, `--check` verifies the SVG and the
API mapping.

Provenance: original project-authored layout and prose, standard Normal and
Poisson formulas, synthetic inputs. No external artwork or data. API
inspection baseline: `release/1.0.1` at `3769aff`.

## Integration and reuse

- **README:** link in the worksheet section, after the probability-functions figure.
- **Accuracy documentation:** link from this note to the contracts and limitations above.
- **User manual and demo worksheets:** candidate for the v1.0.1 manual update (#264)
  and the Tails lesson; this figure does not itself change either.

Suggested caption: “Subtracting a rounded cumulative probability from one loses
the upper tail long before it leaves the Double range; computing the tail
directly keeps it until it truly underflows. Illustration in binary64, not a
certified result.”
