# Methodology guide

How this project obtains a reference value, sets an accuracy contract, keeps its
evidence and runs a numerical study. Each section gives the rule in short and
links the page or file that holds it in full. Where the two differ, the linked
page is right and this guide needs a correction.

| Question | Section | Rule held in |
| --- | --- | --- |
| How is a reference value computed and checked? | [References](#references) | [`benchmark/README.md`](../../benchmark/README.md#reference-integrity) |
| How are a contract and its threshold set? | [Contracts](#contracts) | [`CONTRIBUTING.md`](../../CONTRIBUTING.md#accuracy-tiers) |
| What is measured in Excel, and how is it kept? | [Evidence](#evidence) | [`PROVENANCE.md`](../../benchmark/PROVENANCE.md), [`EXCEL_CERTIFICATION.md`](../EXCEL_CERTIFICATION.md) |
| What is a holdout, and when may it be used again? | [Holdouts](#holdouts) | this guide |
| How is a study registered and judged? | [Studies](#studies) | this guide, and the registration of each study |
| Which study covers a function, and where is its result? | [Index of the studies](../../benchmark/STUDIES.md) | the files of each study |

## References

- **The argument is the Double that Excel passes.** A reference is the exact
  function at the binary64 value of the argument, not at the decimal text of the
  grid. The difference shows wherever the function is steep.
- **The working precision is far above the library's.** References come from
  mpmath, at the digits each generator states. An audited value must agree
  with itself at two working precisions.
- **A small survival is never formed as `1 - CDF`.** It is computed on the upper
  tail. [The table of the generators](../../benchmark/README.md#how-each-generator-computes-a-survival-reference)
  says which route each one takes and where one still subtracts harmlessly.
- **A second route checks the first.** `check_survival_references.py` recomputes
  the survival references of the grids it lists by a direct upper-tail route,
  and by quadrature where both shapes are huge
  ([survival reference basis](../../benchmark/README.md#survival-reference-basis)).
  SciPy checks part of the grids, where it can
  ([reference integrity](../../benchmark/README.md#reference-integrity)).
- **Nothing is computed with the implementation under test**, and two front ends
  of one library count as one source.

What no second route has confirmed is listed on those pages, not assumed right.

## Contracts

- **Registry.** Every accuracy claim is a row of
  [`accuracy_contracts.csv`](../../benchmark/accuracy_contracts.csv): function,
  regime, metric, threshold, domain and the evidence behind it. Source comments
  point to it instead of repeating numbers.
- **Regimes.** One function can have several contracts, because its error
  depends on where it is called. A contract says nothing outside its domain;
  known limits are in
  [`numerical_limitations.csv`](../../benchmark/numerical_limitations.csv).
- **Setting a threshold.** It starts from the worst error measured on the main
  grid, rounded up with headroom, and is frozen only after an independent holdout
  confirms it.
- **Two levels.** The threshold is the *measured target*: a miss is reported. The
  *guarantee*, derived from it by a fixed rule, is what blocks a release
  ([accuracy tiers](../../CONTRIBUTING.md#accuracy-tiers)).
- **Changing a threshold.** It needs its own evidence and review. A threshold is
  never loosened to let a candidate pass. Edit the registry, never the derived
  guarantees.
- **Excel is the floor.** At a measured point the library may not be less
  accurate than Excel by more than the stated floor
  ([Excel as the floor](../../CONTRIBUTING.md#excel-as-the-floor)).

## Evidence

Python computes the references and judges; Excel computes the observed values.
What each kind of change needs is in one table,
[evidence by kind of change](../../CONTRIBUTING.md#evidence-by-kind-of-change).

| Record | What it holds | Rules |
| --- | --- | --- |
| Main grid | The points every contract is scored on | [`COVERAGE.md`](../../benchmark/COVERAGE.md) |
| Holdouts | Points no threshold was set on | [Holdouts](#holdouts) |
| Observation manifests | The source and the grid bytes each export belongs to | [`PROVENANCE.md`](../../benchmark/PROVENANCE.md#two-numerical-evidence-bindings) |
| Certification record | The exact source that Excel compiled and ran | [`EXCEL_CERTIFICATION.md`](../EXCEL_CERTIFICATION.md) |
| Model properties | Random points between the grid points, on Python ports of the VBA | [`VERIFICATION_DEPTH.md`](../VERIFICATION_DEPTH.md#properties-of-the-modelled-routes) |
| Study files | Registration, grid, observations and verdict of one study | [Studies](#studies) |

An observation belongs to the source that produced it. When the code changes, the
points are exported again; only a change proven to leave the code identical keeps
them ([carried certification](../EXCEL_CERTIFICATION.md#carried-certification)).

## Holdouts

A holdout is a set of points chosen and committed before the candidate is
evaluated, and used neither to shape it nor to set its thresholds.

**Rule 1 - reuse** (maintainer, 2027-01-02, #294). Once the results of a
candidate on a holdout have been seen, that holdout is *revealed*. It is no
longer independent evidence for a new choice. It stays as a regression set, and a
new candidate needs new points.

- Results from a Python model count as seen, as much as results from Excel.
- Measuring the library as it stands, after the registration is committed and to
  freeze the values of before, does not reveal the holdout: the candidate and
  its rules are already fixed.
- The standing holdouts of the contracts are revealed sets. They keep confirming
  the contracts that exist; a new contract needs holdout points at other
  arguments.

## Studies

A new kernel or route, and a new or tighter guarantee, need a registered study.

1. **Diagnose** on any points, and say that they are revealed.
2. **Register.** Commit, before the candidate is evaluated and before its VBA is
   written: the defect, the candidate, the functions that call it, the points,
   the acceptance rules, the predictions and the untouched holdout.
3. **Evaluate once.** Export from Excel and judge with the script committed with
   the registration.
4. **Record.** Write the result with every failure, then apply or revert the
   candidate.
5. **Index.** Add or update the study in
   [`studies.json`](../../benchmark/studies.json) and run
   `python3 tools/check_studies.py --write`.

The registration is never rewritten. An amendment is added below it, with its
date and what was already known when it was written.

Acceptance rules and predictions are different things. The rules decide whether
the candidate is accepted. The predictions show whether the cause was understood.

**Rule 2 - falsified prediction** (maintainer, 2027-01-02, #294). A prediction is
falsified when the measured value falls outside the limit registered for it. It
stays in the record with its explanation and is not corrected afterwards. It
rejects the candidate only if the registration says so. Example: prediction B4 of
[`gamma_series_small_shape`](../../benchmark/gamma_series_small_shape/WAVE_RESULT.md).

**Rule 3 - exceptions** (maintainer, 2027-01-02, #294). When an acceptance rule
fails, the verdict by the registered rules is REJECTED, and it stays written.
Only the maintainer can then accept the candidate, and only through exceptions
named one by one with their exact values. Anything worse than those values is
judged again. Example:
[`beta_fraction_study`](../../benchmark/beta_fraction_study/RESULT.md).

Studies older than these three rules keep their own registered rules and their
wording.

## Related pages

- [Index of the studies](../../benchmark/STUDIES.md): issue, scope, status, Excel
  run and result of every study folder.
- [Evaluating published algorithms](../research/METHODOLOGY.md): the longer
  protocol for a method taken from the literature, from the reading of the paper
  to the adoption decision.
- [Release guide](../../RELEASING.md): what is checked before a release.
