# Demo workbook screenshots

The first printed page of nine sheets of the demo workbook
(`Probability-Distributions-Demo.xlsm`, [examples/demo](../../examples/demo/README.md)),
for the README, the wiki and the user manual. Each sheet is shown with its
default inputs and the values desktop Excel computed with macros enabled.

**Documentation, not evidence.** The images show what one Excel build displayed
on one run; they certify no function. The accuracy evidence of the library is
described in [EXCEL_CERTIFICATION.md](../EXCEL_CERTIFICATION.md).

**Note, 2026-12-30.** These images come from the build of the #595 correction
(table headers of Discrete, Comparison and Risk shown in full). The Home sheet
still reads version 1.0.1; regenerate them from the v1.0.2 release build.

## Where the images come from

| Item | Value |
| --- | --- |
| Workflow run | Distribution Explorer, run 52793260266, `screenshots` input set |
| Workbook source commit | `e87b973` |
| Excel | 16.0 build 20729, 64-bit |
| Rendering | each sheet exported as a PDF by Excel, rendered to PNG at 150 dpi by poppler |
| Record | [`assets/demo-screenshots.json`](../../assets/demo-screenshots.json): size and SHA-256 of each file |

The workbook was opened read-only and closed without saving; nothing passed
through the clipboard, so no window, user name, path or other workbook can
appear. The only system detail on the sheets is the Excel build and Windows
version line that the workbook itself writes under "Computed by".

The README sheet is not included.

## The images

### Home

![Home sheet of the demo workbook: the navigation bar on the left, then three tables, what the workbook shows, what it needs (Excel 365 or 2024 for Windows, macros enabled) and how to use it.](../../assets/demo-home.png)

Start page: what the workbook shows, what it needs and how to use it.

### Explorer

![Distribution Explorer sheet: editable inputs for a Normal distribution with mean 0 and standard deviation 1, the input status with macros enabled, single-point results, the start of a spilled grid of density, survival and cumulative values, and density and cumulative charts from -4 to 4.](../../assets/demo-explorer.png)

Choose a distribution and its parameters; every result is a spilled `K_STATS_` formula.

### Probabilities

![Probabilities and Quantiles sheet: a Normal(0, 1) with points a = -1.2 and b = 1.2, the lower, upper and interval probabilities, the quantile at p = 0.95 with its round-trip check, and the density with P(X <= a) and P(a < X <= b) shaded.](../../assets/demo-probabilities.png)

Lower tail, upper tail and interval probabilities, and the quantile that inverts them.

### Parameters

![Parameter Effects sheet: the Normal standard deviation varied over 0.5, 1, 1.5 and 2 with the mean fixed at 0, a table of mean, standard deviation, skewness and P(X > mean + 3 sd) for each curve, and the four density and cumulative curves.](../../assets/demo-parameters.png)

One parameter at a time, four values, the others fixed.

### Comparison

![Comparison sheet: the case normal survival at z = 8 read four ways, Excel's 1-NORM.S.DIST(8,TRUE) giving 0 correct digits, the library 15.8 and SciPy 14.2 against a 50-digit mpmath reference, and a bar chart of correct digits for every case.](../../assets/demo-comparison.png)

Excel's own functions, the library and SciPy on the same inputs, each graded against a 50-digit reference.

### Tails

![Extreme Tails sheet: the Standard Normal upper tail from z = 1 to 40, correct digits of the direct survival path staying near 16 while 1 - CDF falls to 0 near depth 16, and the log10 of the values down to the Double range limit 2.2E-308.](../../assets/demo-tails.png)

Direct survival against `1 - CDF`, down to the limit of the Double range.

### Discrete

![Discrete sheet: a Binomial with n = 100 and p = 0.02, the probability of exactly, at most, fewer than, at least and more than k = 5 defaults with each formula, the quantile at q = 0.99, and bar charts of the mass and the cumulative steps.](../../assets/demo-discrete.png)

Binomial and Poisson counts: a threshold read four ways, and quantiles that are steps.

### Risk

![Risk sheet: value at risk and expected shortfall of a 1,000,000 position over 10 days at 99%, Normal against Student t with 4 degrees of freedom at the same variance, the loss densities with both VaR lines, and P(L > x) on a log scale.](../../assets/demo-risk.png)

Value at risk and expected shortfall, Normal against Student t at the same variance.

### Diagnostics

![Errors and Diagnostics sheet: K_STATS_Gamma_InverseCumulative(0.95, 2, 1.5) returning 7.1158 with an empty Status, what the result means, the domain of the function, a sweep of the probability from 0 to 1 with 99 numbers and 2 #NUM!, and the chart of the returned values.](../../assets/demo-diagnostics.png)

What each function returns on valid input, at the edge of its support and on input it refuses.

## Wiki integration

| Wiki page | Image |
| --- | --- |
| Home | `demo-home.png`, `demo-explorer.png` |
| Getting Started | `demo-explorer.png` |
| Probability functions | `demo-probabilities.png` |
| Choosing a distribution | `demo-parameters.png` |
| Excel Comparison | `demo-comparison.png` |
| Numerical Accuracy and Design | `demo-tails.png` |
| Discrete Distributions | `demo-discrete.png` |
| StudentT, ChiSquare and F Family | `demo-risk.png` |
| Error Handling and Diagnostics | `demo-diagnostics.png` |

The wiki links to the files on GitHub, so an image appears there once this
folder is on the branch the link names.

## Regenerate

When the workbook changes:

1. Run the Distribution Explorer workflow by hand with the `screenshots` input
   set ([examples/demo/README.md](../../examples/demo/README.md#documentation-screenshots)).
2. Download its `demo-screenshots` artifact and unpack it.
3. Run, with Pillow installed:

   ```text
   python tools/demobuild/select_screenshots.py --input <unpacked artifact> --run <run id>
   ```

   It re-encodes the first page of each sheet losslessly (and checks that no
   pixel changed) and rewrites `assets/demo-screenshots.json`.
4. Review every image before committing it, and update the run, commit and
   build in this note and the alt texts that quote values.

The images are not byte-reproducible: another Excel build or font set draws
them differently.
