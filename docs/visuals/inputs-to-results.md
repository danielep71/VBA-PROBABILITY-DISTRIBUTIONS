# From inputs to results

![Six steps from a question to a checked result, with one worked example. 1 Choose the distribution: a positive waiting time, Gamma. 2 Supply the parameters: Shape 2 and ScaleParam 1.5, a scale, not a rate. 3 Select the function and the tail: Density or PMF, Cumulative, Survival, InverseCumulative, InverseSurvival. 4 Calculate: =K_STATS_Gamma_InverseCumulative(0.95, 2, 1.5) in a worksheet, or the same call in VBA with a Status variable. 5 Interpret: 7.1158, the 95th percentile. 6 Handle errors: #NUM! with the Status message for a probability of 1 or a shape of 0; #VALUE! for an unexpected runtime failure.](../../assets/inputs-to-results.png)

[SVG](../../assets/inputs-to-results.svg) · [PNG](../../assets/inputs-to-results.png) · [Choosing a distribution](choosing-distribution.md) · [Probability functions](probability-functions.md)

**Caption:** the path from a question to a checked result, with one worked
example: the 95th percentile of a Gamma waiting time with shape 2 and scale 1.5
is 7.1158.

**Illustration, not evidence.** The figure is not an Excel run and certifies no
function. The generator checks every signature, default, failure message and
number it draws against the repository or recomputes it with mpmath; a changed
fact stops it.

## The six steps

| Step | What to do | In the example |
| --- | --- | --- |
| 1. Choose the distribution | Match what one observation measures to a family: support, mechanism, tails. The [decision guide](choosing-distribution.md) lists the candidates. | A positive waiting time: Gamma. |
| 2. Supply the parameters | Use the function's parameter convention and stay inside its domain. Only the seven Normal functions have optional parameters, `Mean = 0` and `StdDev = 1`; every other argument is required. | `Shape = 2`, `ScaleParam = 1.5`. `ScaleParam` is a scale, not a rate, so the mean is 2 × 1.5 = 3. Both must be finite and positive; `Shape` must also be below 1E100. |
| 3. Select the function and the tail | Density (PMF for discrete families) for a height; `Cumulative` for P(X ≤ x); `Survival` for P(X > x), called directly rather than as 1 − `Cumulative`; `InverseCumulative` for x at a lower-tail probability; `InverseSurvival`, for Standard Normal, Normal and Lognormal only, for x at an upper-tail probability. | x with P(X ≤ x) = 0.95: `K_STATS_Gamma_InverseCumulative`. |
| 4. Calculate | In a worksheet the cell shows the value or an error. In VBA pass a `String` variable as the last argument, `Status`, to receive the reason. | `=K_STATS_Gamma_InverseCumulative(0.95, 2, 1.5)`; in VBA `X = K_STATS_Gamma_InverseCumulative(0.95, 2#, 1.5#, S)` with `X As Variant` and `S As String`. |
| 5. Interpret the result | Read the value in the units of the variable. On success `Status` is empty. | 7.1158: 95% of waiting times are at most 7.1158. `K_STATS_Gamma_Cumulative(7.1158, 2, 1.5)` returns 0.95 to six decimals. |
| 6. Handle errors | The function returns an error value, never a guess. Test `IsError` in VBA and read `Status`. | A probability of 1 returns `#NUM!` with "Probability must be strictly between 0 and 1"; a shape of 0 returns `#NUM!` with "Shape must be a finite strictly positive number within the parameter-magnitude guard (< 1E100)". |

`#NUM!` means the request is outside the function's domain or its supported
range; `#VALUE!` means an unexpected runtime failure. The full list of failure
classes is on the wiki page
[Error Handling and Diagnostics](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Error-Handling-and-Diagnostics).
`K_STATS_NormalStandard_InverseCumulativeFast` is the one public function
without `Status`: it returns a `Double`.

Install the modules as [INSTALLATION.md](../../INSTALLATION.md) describes. Every
public function and its arguments are listed in [PUBLIC_API.md](../PUBLIC_API.md)
and [PUBLIC_API.txt](../PUBLIC_API.txt); common problems are on the wiki page
[Troubleshooting](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/wiki/Troubleshooting).

## What the generator checks

`--verify` fails unless all of these hold:

- the signature of `K_STATS_Gamma_InverseCumulative` in `docs/PUBLIC_API.txt`
  (argument names, order, types and the optional `Status`);
- the Gamma `Density`, `Cumulative`, `Survival` and `InverseCumulative`
  functions exist, and some family has a `PMF`;
- `InverseSurvival` exists for exactly Standard Normal, Normal and Lognormal;
- the only optional value parameters are the Normal `Mean = 0` and
  `StdDev = 1`, and every public function but
  `K_STATS_NormalStandard_InverseCumulativeFast` takes `Status`;
- the first two failure messages of the function in
  `src/modules/M_STATS_PROBDIST_CONTINUOUS.bas` are the two drawn, its success
  path clears `Status` and its failure path returns `#NUM!`, and
  `PROB_SetStatus` stores the message unchanged;
- the 0.95 quantile of Gamma(2, scale 1.5), computed with mpmath at 40 digits,
  rounds to 7.1158, and the Gamma cumulative at 7.1158 is within 1E-6 of 0.95.

## Regenerate

```sh
python -m pip install CairoSVG==2.8.2 mpmath
python docs/visuals/generate_inputs_to_results.py --png --verify
python docs/visuals/generate_inputs_to_results.py --check --png --verify
```

The PNG is rendered from the SVG at 2400 × 3020 with Cairo and DejaVu Sans;
byte comparison assumes the same renderer and fonts. `--check` without `--png`
checks the SVG alone.

## Integration

| Destination | Placement |
| --- | --- |
| README | Quick start, before "1. Import the production modules". |
| Wiki | Getting Started, after the opening paragraph; a link from Error Handling and Diagnostics. Delivered as a patch, with links to this note. |
| User manual (#264) | The getting-started chapter, before the first worksheet example. |
| Demo workbook (#262) | The Home sheet's "How to use it" table can follow the same six steps. |
