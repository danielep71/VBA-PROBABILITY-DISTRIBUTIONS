# 14. The demo workbook

From v1.0.1 each release also carries a demo workbook, `Probability-Distributions-Demo.xlsm`. It shows the library at work on ten sheets: what the functions return, how the tails behave, how the library compares with Excel's own functions, and what happens on bad input. Every number on its sheets is a live call to a `K_STATS_` function of the embedded modules.

The demo is a set of worked examples, not a certification. The guarantees of the library are those of chapter 10; a far-tail point that a sheet shows is measured on that run and does not extend them.

## 14.1 Download and open

Download the file from the assets of the release:

```text
https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/download/v1.0.1/Probability-Distributions-Demo.xlsm
```

The release notes give its SHA-256 and the workflow run that built it. Check the digest before you open the file, as in section 3.4. The workbook is built from the release tag and accepted on that exact file, by the Excel runner and by a person at desktop Excel; a workbook built from any other commit, such as a workflow artifact, is a test build.

What it needs:

- desktop Excel for Windows with dynamic arrays: Microsoft 365 or Excel 2024. Only 64-bit Excel 16.0 has been tested;
- macros enabled. A downloaded file opens with its macros blocked: close it, open its Properties in Windows Explorer, tick **Unblock**, and open it again. Your organisation's policy decides whether you may do this; do not work around it;
- no Python. The Comparison sheet stores the values it needs (section 14.6).

With macros off nothing is live: the sheets show the values the file was saved with, and an edited input turns the results into `#NAME?`. The **Macros** cell of each sheet reads `ENABLED` or `DISABLED`, and a red line appears above the tables when it is disabled.

## 14.2 Start Here: the Home sheet

Home is the first tab. It has five tables: what the workbook shows, what it needs, how to use it, a colour legend, and a link to every other sheet with its section. The links target defined names, so they work with macros disabled.

![The Home sheet: the navigation bar on the left, then the tables of what the workbook shows, what it needs and how to use it.](../../../assets/demo-home.png)

*Home, as desktop Excel displayed it in one run.*

The last sheet, README, records the library version, the source commit of the workbook and the Excel that built it.

## 14.3 Navigation and the Ribbon

The sheets are grouped in five sections: **Start** (Home), **Explore** (Explorer, Probabilities, Parameters), **Accuracy** (Comparison, Tails), **Applications** (Discrete, Risk) and **Reference** (Diagnostics, README).

Column A of every sheet holds the navigation bar: one button per sheet, in those sections, with the current sheet highlighted. The bar works without macros.

The workbook adds one Ribbon tab, **Probability Distributions** (keytip `PD`). Its commands need macros:

| Command | Keytip | What it does |
| --- | --- | --- |
| Recalculate | `R` | Recalculates every sheet of this workbook and redraws its charts. No other workbook is recalculated. |
| Reset inputs | `A` | Puts the inputs of the active sheet back to its example, after you confirm. Cancel changes nothing; other sheets are not changed. It is disabled on Home and README. |
| Go to | `G` | The button opens Home; its menu lists every sheet under the section names. |
| Navigation bar | `B` | Hides or shows column A and the bar on every sheet, for this session. The workbook is always saved with the bar shown. |

The commands act on the demo workbook only, never on another open workbook. After a reset of the VBA project, the Ribbon keeps the states it shows until the workbook is reopened.

## 14.4 How every sheet is laid out

Each sheet with inputs follows the same layout:

- **Editable inputs**, top left: the yellow cells. Select one to read its input message; a value outside its limits is refused with an error alert. A list cell offers its choices.
- **Read the results**, beside them: how to read the sheet, in a few lines.
- **Input status**: `OK`, or the input that is not valid and why.
- **Results**, below. On most sheets the formula of each result is written beside it, so you can copy it into your own workbook.
- **Charts** on the right.

The result cells are locked so that a formula is not overwritten by mistake; this is an editing aid, not a security boundary. **Reset inputs** restores the example of the active sheet.

The figure in section 14.6 numbers these parts on a real sheet.

## 14.5 The Explore sheets

**Explorer** shows one distribution at a time, among 16: Normal, Lognormal, Student t, Chi-square, F, Gamma, Beta, Exponential, Weibull and Uniform, and Binomial, Poisson, Geometric, Negative binomial, Hypergeometric and Discrete uniform. Choose the distribution: its parameters, probe point and plot window are loaded. The sheet gives the density or mass, the cumulative and the survival probability at the probe point, the quantile at a probability p, a spilled grid of the three functions over the plot window, and their charts. Reset restores Normal(0, 1).

**Probabilities** gives the lower tail, the upper tail and the interval probability between two points a and b, and the quantile at p with its round-trip check. An interval is computed from the tail that keeps its digits: S(a) - S(b) when F(a) is above one half, F(b) - F(a) otherwise. For a discrete distribution a and b are whole numbers and $P(X \le a)$ includes a.

**Parameters** varies one parameter over four values with the others fixed, draws the four densities and cumulative functions, and tabulates the mean, standard deviation, skewness and a tail probability of each curve.

## 14.6 The Accuracy sheets

**Comparison** puts Excel's own function, the library and SciPy side by side on 29 cases, each graded against a 50-digit mpmath reference. Excel is one of the three implementations, not the yardstick. Correct digits are $-\log_{10}$ of the relative difference, at most 16; the grades are *reference* from 12 digits and *report* from 6. Where Excel has no usable value the grade is red (*wrong*) or amber (*no function*).

![The Comparison sheet with ten numbered parts: 1 navigation, 2 editable inputs, 3 how to read it, 4 input status, 5 Excel's formula =1-NORM.S.DIST(8,TRUE) and the library's =K_STATS_NormalStandard_Survival(8) with their values, 6 the mpmath and SciPy references, 7 each value graded against the reference: Excel 0 correct digits and wrong, the library 15.8 and SciPy 14.2, 8 provenance, 9 the correct-digits chart, 10 the table of every case.](../../../assets/worksheet-anatomy.png)

*The Comparison sheet with its parts numbered, from one Excel run (64-bit Excel 16.0). The figure names the SHA-256 of the workbook it shows; the decimal commas are that computer's regional setting. Its provenance and how to reproduce it are in `docs/visuals/worksheet-anatomy.md`.*

The case in the figure is the upper tail of the Standard Normal at z = 8. `=1-NORM.S.DIST(8,TRUE)` returns 0: the cumulative value rounds to 1 before the subtraction. `K_STATS_NormalStandard_Survival(8)` computes the tail directly (section 7.3).

*Optional Python in Excel.* The SciPy values are stored with the versions that produced them, so the sheet needs no Python. If your Excel offers Python in Excel, you can paste the SciPy code of the selected case into an `=PY()` formula in the cell **Your =PY() value (optional)**: its result is graded like the others. Left empty, the stored value stands in. Python in Excel runs in Microsoft's cloud; use it only where your organisation allows it.

**Tails** follows a ladder of points from the body of a distribution to beyond 2.2E-308, the smallest positive number a cell holds, in 13 scenarios. It sets the library's direct path (a survival function, or `LogPMF`) against the alternative (`1 - CDF`, or the logarithm of the mass). Its statuses tell two things apart: *zero: cancellation*, where `1 - CDF` is 0 although the true tail can be stored, and *zero: underflow*, where the true value is below 2.2E-308 and every method returns 0. The reference is mpmath at 60 digits, never `1 - CDF`. The library has no log-survival or log-CDF, so a continuous tail below 2.2E-308 is not available from it; only the discrete families have `LogPMF` (section 7.6).

## 14.7 The Applications sheets

**Discrete** reads a count two ways that are easy to get wrong, for a Binomial (n trials, probability p) or a Poisson (a rate times an exposure). The default is 100 loans that default independently with probability 2%.

- *Four readings of a threshold k*: at most k, $P(X \le k)$; fewer than k, $P(X \le k-1)$; at least k, $P(X > k-1)$; more than k, $P(X > k)$. Each is its own call; a survival value is never `1 - CDF`.
- *A quantile is a step*: Q(q) is the smallest k with $F(k) \ge q$, so $F(Q-1) < q \le F(Q)$ (section 7.5). The sheet shows both values and the check.

**Risk** applies the distributions to four uses: a value at risk and an expected shortfall, a Normal against a Student t with the same variance, the probability of a loss above a threshold, and the count of defaults of a portfolio. A loss is positive when money is lost. Daily returns are assumed independent with the same mean and volatility; the defaults are assumed independent, which makes the tail of the count thinner than that of a real, correlated portfolio. The sheet states these assumptions beside the results.

## 14.8 The Diagnostics sheet

**Diagnostics** shows what a function returns on valid input, at the edge of its support and on input it refuses, for 28 public functions. Choose a function and type any arguments, a negative shape or a text included. The sheet gives the value returned, its kind (a number, `#NUM!` or `#VALUE!`), the `Status` text the library wrote, what it means and what to do, and the domain of the function as chapter 6 states it.

A worksheet formula cannot read `Status` (section 5.6). The sheet reads it with a small VBA function of its own that makes the same call from VBA; you can do the same in your own code, as section 9.5 shows. A table of thirty calls lists each outcome with the rule of chapter 9 that gives it.

## 14.9 Using the formulas in your own workbook

Every result of the demo comes from public `K_STATS_` calls. To use one in your own workbook, import the six modules as chapter 4 describes, then copy the formula. The demo's own modules (navigation, Ribbon, reset, charts) are not part of the library: do not import them into your workbook.
