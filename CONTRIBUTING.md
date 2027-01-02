<div align="center">

# 🤝 Contributing to VBA Probability Distributions

### Tail-aware numerical probability functions for pure Excel VBA

[![Contributions](https://img.shields.io/badge/Contributions-Welcome-2ea44f?style=flat-square)](#ways-to-contribute)
[![Conduct](https://img.shields.io/badge/Conduct-Required-6f42c1?style=flat-square)](CODE_OF_CONDUCT.md)
[![Security](https://img.shields.io/badge/Security-Private_reporting-d73a49?style=flat-square)](SECURITY.md)
[![Workflow](https://img.shields.io/badge/Workflow-Source--first-0969da?style=flat-square)](#source-first-vba)
[![License](https://img.shields.io/badge/License-MPL_2.0-217346?style=flat-square)](LICENSE)

<br>

**Focused scope · Reviewable source · Reproducible evidence · Honest limitations**

<br>

[Start here](#start-here)
&nbsp;·&nbsp;
[Workflow](#development-workflow)
&nbsp;·&nbsp;
[VBA rules](#source-first-vba)
&nbsp;·&nbsp;
[Validation](#validation-and-evidence)
&nbsp;·&nbsp;
[Pull requests](#pull-requests)

</div>

---

Thank you for helping improve **VBA Probability Distributions**.

Contributions are welcome when they strengthen correctness, clarity,
maintainability, compatibility, documentation, tests, or reproducibility. The
standard is not simply that a change works once: another person must be able to
review it, reproduce the evidence, and understand its operational boundaries.

Participation is governed by the [Code of Conduct](CODE_OF_CONDUCT.md).
Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md);
never disclose sensitive details in a public issue or pull request.

---

<a id="start-here"></a>

## 🧭 Start here

Before opening work:

1. Read the README, this guide, the [Code of Conduct](CODE_OF_CONDUCT.md),
   [Security Policy](SECURITY.md), and [CHANGELOG.md](CHANGELOG.md).
2. Search open and closed issues and pull requests for related work.
3. Open an issue before a non-trivial feature, public-API change, dependency,
   architectural change, compatibility break, or broad refactor.
4. Agree the observable contract and validation approach before implementation.
5. Keep credentials, personal/client data, proprietary workbooks, and restricted
   reference material out of the repository.

Small documentation corrections and narrowly obvious fixes may go directly to a
focused pull request.

> [!IMPORTANT]
> Numerical equivalence that looks obvious must still be measured. VBA does not
> short-circuit And or Or, and an assignment used to force a Double rounding
> boundary may be correctness-critical.

---

<a id="ways-to-contribute"></a>

## 🌱 Ways to contribute

| Contribution | Good first action |
|---|---|
| 🐛 Reproducible defect | Open an issue with minimal inputs, expected behavior, observed behavior, and environment. |
| ✨ Feature or API change | Open an issue describing users, contract, alternatives, compatibility, and validation. |
| 🧪 Tests or reference evidence | Explain provenance, independence, precision, coverage, and expected failure detection. |
| 📖 Documentation | Identify the affected behavior and keep examples executable and current. |
| ⚙️ Repository/tooling | Explain developer impact, failure behavior, portability, and maintenance cost. |
| 🔐 Security concern | Follow [SECURITY.md](SECURITY.md); do not open a public report. |
| 💬 Usage question | Use the repository's supported discussion or issue channel without sensitive data. |

A proposal may be adapted, deferred, or declined when it is out of scope,
duplicates an existing capability, weakens a contract, or creates maintenance
cost disproportionate to its benefit.

---

## 📁 Repository model

This is a **source-first numerical library**. The Git diff, not an opaque workbook, is
the review artifact.

| Location | Purpose |
|---|---|
| `src/modules/` | Authoritative exported distribution and numerical-kernel modules |
| `src/workbook/` | The Explorer workbook: macro-free template, Ribbon, workbook events and its own modules (see [src/README.md](src/README.md)) |
| `tests/` | Fast deterministic VBA regression and contract tests |
| `benchmark/` | High-precision external accuracy gate and evidence |
| `docs/` and wiki | API, architecture, accuracy, and diagnostics |
| `ci/` | Windows/Excel runner adapter |
| `tools/` | All static repository checks (see [tools/README.md](tools/README.md)) |
| `benchmark/` Python tools | Manifests, error computation, source validation and negative controls |

The README and current tree are authoritative if a listed optional directory is
not present.

---

<a id="development-workflow"></a>

## 🌿 Development workflow

1. Fork or clone the repository and start from the active release branch
   (currently `release/1.0.2`), or from `main` when no release branch is
   active.
2. Create a short, focused branch such as `fix/clear-description`,
   `feat/clear-description`, `docs/clear-description`, or
   `test/clear-description`.
3. Reproduce the existing behavior before changing it.
4. Define the intended contract, affected callers, compatibility impact, and
   evidence plan.
5. Make the smallest coherent source change; do not mix unrelated formatting,
   refactoring, generated files, or cleanup.
6. Compile and run the relevant static, regression, host, and manual checks.
7. Re-export changed VBA components and review the complete text/binary diff.
8. Update documentation and release notes required by the change.
9. Push the branch and open a pull request with evidence and limitations.

Every change, including mine, reaches `main` through a pull request; there is
no direct-push path. Pull requests are merged with a merge commit, so every
commit on the branch reaches `main`: keep each one focused and valid on its own.
While a release branch such as `release/1.0.2` is active, open task pull
requests against it rather than `main`. The complete rules, including atomic
evidence changes, release branches and certification after merge, are in the
[merge convention](RELEASING.md#merge-convention).

### Commit discipline

Write imperative, specific subjects, normally in this form:

```text
fix: preserve formulas during write-back
feat: add explicit tail calculation
test: cover cleanup after initialization failure
docs: clarify supported Office environments
chore: harden repository validation
```

Keep commits reviewable. Reference the issue when one exists. Do not include
secrets, private links, generated attribution boilerplate, or unverifiable test
claims in commit messages.

Reference an issue in a commit message with `Refs #N` only, and write the same
in a squash message. Never write `closes`, `fixes` or `resolves` before an
issue number there: GitHub acts on those words when the commit reaches `main`,
so a commit made on a release branch would close the issue at the next
integration, whatever its state by then. `tools/check_closing_keywords.py`
fails a pull request whose commits use one. A commit that is already pushed is
not rewritten; it is recorded in `.github/closing-keyword-exceptions.json` with
what is done about the issues it names.

---

<a id="source-first-vba"></a>

## 📦 Source-first VBA

Exported source is authoritative.

- Use `Option Explicit`.
- Preserve the repository's VBE export metadata, module names, encoding, and
  line-ending policy.
- Match `.bas`, `.cls`, and `.frm` filenames to their component identity.
- Keep every required `.frm` / `.frx` pair together; treat `.frx` as binary.
- Do not edit a binary form resource as text.
- Do not use a workbook or add-in as the only record of a code change.
- Do not commit Office lock files, recovery copies, local exports, test output,
  or generated binaries unless the repository explicitly designates them as
  source.
- Qualify workbook, worksheet, range, and application references.
- Avoid implicit active-workbook, active-sheet, selection, and default-member
  dependencies.
- Keep `On Error Resume Next` scopes narrow and intentional.
- Preserve useful diagnostic context and clean up on success and failure.
- Avoid new references, APIs, dependencies, or platform assumptions until their
  support and deployment impact is agreed.

### Public contracts and compatibility

Treat documented procedures, functions, classes, enums, parameters, defaults,
return values, errors, side effects, workbook formats, and supported platforms
as contracts.

A contract-changing contribution must:

1. identify affected callers and migration needs;
2. explain what changes and what remains unchanged;
3. add or update regression coverage;
4. update user-facing documentation and examples; and
5. state whether the release impact is patch, minor, or major.

Do not make an internal helper public merely to simplify a test. Use an explicit
test seam where the project supports one.

### Excel state ownership

Assume these surfaces belong to the caller or host unless the project explicitly
owns them:

```text
Application.Calculation
Application.EnableEvents
Application.ScreenUpdating
Application.DisplayAlerts
Application.StatusBar
active workbook / worksheet / selection
window styles, shortcuts, timers, names, links, connections, and shapes
```

Capture state before changing it. Restore only state the component successfully
changed and still owns. Cleanup must not conceal the original failure.

---

## 🧩 Project engineering contract

| Area | Required behavior |
|---|---|
| **Parameterization** | State distribution parameterization, support, units, cumulative/tail convention, and worksheet error behavior. |
| **Numerical kernels** | Preserve guarded arithmetic, cancellation-safe forms, convergence limits, and forced binary64 rounding boundaries where load-bearing. |
| **Independent evidence** | Expected values must come from an independent implementation or authoritative source, never the VBA path under test. |
| **Reachability** | Predict affected public callers and movement before changing a shared kernel; compare prediction with measured movement. |
| **Public errors** | Preserve the documented `#NUM!` / `#VALUE!`, underflow, non-convergence, and optional status contracts. |
| **Module identity** | Keep one file per module and match each `.bas` filename to `Attribute VB_Name`. |

---

<a id="validation-and-evidence"></a>

## 🧪 Validation and evidence

Validation must be proportional to risk and reproducible from the exact source
under review.

- Run all static checks (see [tools/README.md](tools/README.md)) with
  `python3 tools/run_static_checks.py --strict`.
- Compile the complete VBA project.
- Run the affected family suite and `Test_STATS_PROBDIST_RunAll`.
- Run the external benchmark and its accuracy contracts for numerical changes.
- Test central, boundary, tail, invalid-domain, underflow/overflow, inverse, and round-trip behavior as applicable.
- Record exact commit, Excel/Office bitness, reference system/version/precision, tested points, tolerance, worst observed error, and failures.

When source changes, follow [the provenance procedure](benchmark/PROVENANCE.md) and [exact-SHA certification](docs/EXCEL_CERTIFICATION.md): certify the source candidate in Excel; export the selected grids and environment; finalize the certification record; bind the corresponding manifests; regenerate summaries; commit the evidence together; then validate the retained record against the committed grid bytes. The self-hosted runner can export the main and holdout grids unattended; the same document describes that path and the manual fallback. Never rebind old measurements to new code.

### Accuracy tiers

Each accuracy contract carries a **guarantee** and a **measured target** (#327).
The guarantee gates the release: `max(target, 1E-13)` for forward relative
errors, `max(target, 1E-12)` for inverses, and the target itself for absolute
and residual metrics. The balanced Beta CDF and survival had `max(target,
2E-13)` until #175 repaired their prefactor; they follow the forward rule. The target is the threshold in `benchmark/accuracy_contracts.csv`; a
change that keeps every result inside its guarantee but misses a target is
reported as "PASS · target missed" and does not block. Never edit
`benchmark/accuracy_guarantees.csv`: change the registry and run
`python benchmark/accuracy_tiers.py --write`.

Independently of the tiers, a silent wrong value (relative error above 1E-6,
or an exact 0 or 1 where the reference differs), a monotonicity reversal, a
`P + Q` mismatch or a wrong worksheet error always fails. Design a numerical
change against the guarantee; spend effort on the target only when it is cheap.

### Excel as the floor

The library must not be less accurate than Excel, by more than the floor
below, at any point where the two have been compared. This is a release
rule, and it works in two steps.

- **For a release.** Where a function has a native Excel counterpart, Excel's
  result is closer to the high-precision reference than the library's, and
  the library's error is above the floor, the library is corrected. Above the
  floor the cost per call does not decide. A result inside its guarantee is
  still a defect if Excel does better at that point by more than the floor.
- **Below the floor, and beyond Excel.** Where the library's error is within
  the floor, or the library is already at least as accurate as Excel, more
  accuracy is not required for the release. A further improvement is weighed
  against its cost per call and its complexity, case by case; a route that is
  many times slower is not taken for a gain below the floor.

The library is **inferior** at a point when Excel's relative error is smaller
than the library's and the library's is above **1E-12**. The floor was 1E-14
until 2026-12-01. It was raised when the cost of the routes that reach 1E-14
was measured (`benchmark/pair_route_cost/RESULT.md`): they take 7 to 350
times as long per call, and Excel itself is above 1E-13 at many of the same
points.

The rule speaks of measured points. The comparison is published in
`benchmark/excel_function_map/`: the grids, both sides, the references and
the verdicts. It makes no claim about arguments that were not compared.

The comparison as it stands, regenerated by `floor_check.py` from the
exported grid:

<!-- BEGIN excel-floor summary: generated by benchmark/excel_function_map/floor_check.py. Do not hand-edit. -->

Measured points of `benchmark/excel_function_map/excel_floor_grid.csv`, judged at the floor of 1E-12 by `floor_check.py`. Worst errors are relative to the reference; a discrete inverse is judged by its count and has no relative error.

| Family | Compared | Not compared | Library worst | Excel worst | Excel above 1E-13 | Library closer | Same error | Inferior |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Beta | 387 | 0 | 2.8E-13 | 5.4E+104 | 52 | 221 | 39 | 0 |
| Binomial | 157 | 0 | 7.8E-15 | 6.3E-13 | 4 | 61 | 18 | 0 |
| ChiSquare | 138 | 20 | 3.5E-15 | 1.0E+00 | 5 | 43 | 39 | 0 |
| Exponential | 14 | 0 | 1.1E-16 | 1.1E-16 | 0 | 1 | 13 | 0 |
| F | 148 | 33 | 7.2E-15 | 7.3E-07 | 34 | 93 | 21 | 0 |
| Gamma | 111 | 8 | 9.1E-14 | 1.1E+03 | 41 | 68 | 10 | 0 |
| Geometric | 45 | 0 | 1.6E-15 | 1.0E-15 | 0 | 15 | 25 | 0 |
| Hypergeometric | 54 | 0 | 4.3E-14 | 1.0E+00 | 1 | 35 | 12 | 0 |
| Lognormal | 60 | 0 | 2.4E-14 | 4.7E-14 | 0 | 33 | 24 | 0 |
| NegativeBinomial | 102 | 0 | 5.5E-15 | 1.3E-13 | 1 | 47 | 28 | 0 |
| Normal | 63 | 0 | 2.9E-15 | 3.3E-15 | 0 | 26 | 32 | 0 |
| NormalStandard | 103 | 0 | 1.5E-15 | 1.7E-15 | 0 | 62 | 31 | 0 |
| Poisson | 33 | 0 | 1.4E-15 | 1.5E-13 | 1 | 17 | 10 | 0 |
| StudentT | 158 | 0 | 1.8E-14 | 6.9E-09 | 6 | 35 | 39 | 0 |
| Weibull | 14 | 0 | 8.1E-16 | 3.4E-16 | 0 | 1 | 9 | 0 |
| **All** | 1587 | 61 | | | 145 | 758 | 350 | 0 |

Outside the rule by decision, and not counted above: `NormalStandard_InverseCumulativeFast`, approximation by design: the fast inverse is documented as approximate and is not held to Excel's accuracy (maintainer, 2026-11-25).

<!-- END excel-floor summary -->

Compare like with like: the same arguments (Excel truncates some, such as
degrees of freedom, to integers), the best direct Excel formula for the
quantity (a right-tail function where one exists, not `1 - CDF`), and the
same reference. A point where Excel returns an error or has no counterpart
is not a comparison.

Functions that are approximations by design, such as the fast inverses, are
outside the rule: they trade accuracy for speed on purpose and say so. A point
that is inferior but is not corrected for the release is recorded against an
issue in `benchmark/excel_function_map/floor_dispositions.json`; the check
fails on an inferior point without such a record.

### Evidence by kind of change

The evidence a change needs depends on what it can break (#328):

<!-- BEGIN evidence rules -->
| Change | Evidence required |
| --- | --- |
| New numerical claim: a new kernel or route, a new or tighter guarantee | A preregistration with predictions, frozen before evaluation, and an untouched holdout |
| Defect fix inside existing guarantees | A regression test for the defect, and the main-grid export of the batch wave that certifies it |
| VBA change with identical code: comments, layout, a refactor proven equivalent | The existing certification, reused under #301; no wave |
| Python, CI or documentation only | The static checks and the evidence-tool suite |
<!-- END evidence rules -->

- **Batched Excel waves.** One Excel wave certifies a batch of merged changes
  on `release/*`, not each pull request. A pull request runs the VBA suites it
  selects (#299).
- **One home per number.** Assertion counts, row counts, blocker lists and
  timings live in their records and are generated into the README assurance
  block, or linked. Never copy them into prose:
  `tools/check_restated_counts.py` fails on a count restated in `docs/*.md`.
- **Frozen means frozen, and only that.** Preregistrations, designs and
  retained evidence are never rewritten. Everything else is edited normally.
- **Studies.** When a holdout may be used again, when a prediction is
  falsified and who can accept an exception are in the
  [methodology guide](docs/methodology/README.md#holdouts). Every study folder
  has an entry in `benchmark/studies.json`.

### Evidence principles

- Test the behavior, not only the implementation path.
- Add a permanent regression for every corrected defect.
- Include ordinary, boundary, invalid-input, error, and cleanup paths.
- Use an independent source for expected numerical results.
- State skips and unavailable environments explicitly; a skipped check is not a
  pass.
- Do not claim compatibility, accuracy, performance, or certification beyond
  what was actually observed.
- Treat cleanup failures and incomplete runs as failures.
- Never generate expected values with the implementation under test.

### Suggested evidence block

```text
Source
------
Commit / tag:
Files or components changed:

Environment
-----------
Excel:
Office bitness:
Operating system:
Locale / date system:
Deployment or host:

Checks
------
Compile:
Static checks:
Focused tests:
Full regression:
Manual / UI / platform checks:
Cleanup:

Evidence
--------
Independent reference and version:
Inputs / workload:
Tolerance or acceptance rule:
Expected:
Observed:
Worst discrepancy / dispersion:

Limitations
-----------
Skipped or unverified:
Follow-up:
```

Remove non-applicable fields, but do not omit a material limitation.

---

## 📖 Documentation and release notes

Installation or packaging changes must keep [INSTALLATION.md](INSTALLATION.md) current. Release preparation must follow [RELEASING.md](RELEASING.md).

Update the README and affected wiki pages for public functions, architecture, numerical accuracy, kernels, diagnostics, and testing. Keep examples and parameter descriptions synchronized.

Documentation must say:

- what users can rely on;
- inputs, outputs, defaults, side effects, and failure behavior;
- supported and untested environments;
- installation or migration steps;
- numerical or platform assumptions; and
- any known limitation introduced or exposed by the change.

Do not edit a released version or tag merely to describe unreleased work. Release
numbers, artifacts, hashes, and dates belong to the repository's release
workflow.

---

## 🔐 Security, privacy, and provenance

- Follow [SECURITY.md](SECURITY.md) for vulnerability reports.
- Use synthetic, anonymized, or explicitly redistributable examples and data.
- Remove names, email addresses, account identifiers, workbook properties,
  document metadata, credentials, tokens, private URLs, and machine-specific
  paths.
- Verify the license and redistribution rights of copied code, formulas,
  reference tables, images, and generated material.
- Cite material algorithms and external reference data precisely enough for a
  reviewer to verify them.
- You remain responsible for the correctness, licensing, security, and
  reviewability of tool-assisted contributions.

---

<a id="pull-requests"></a>

## 🚀 Pull requests

A pull request should answer:

```text
What problem does this solve?
What observable contract changes?
What remains compatible?
How was it validated from this exact source?
What evidence is independent?
What remains unverified?
```

### Checklist

```text
[ ] Scope is focused and the related issue is linked
[ ] Public API, compatibility, and release impact are assessed
[ ] Exported VBA source and required binary companions are synchronized
[ ] Relevant compile, static, regression, and manual checks are recorded
[ ] Numerical/performance evidence is independent and reproducible where relevant
[ ] Error, boundary, recovery, and cleanup paths are covered
[ ] Caller-owned Excel state and platform/bitness concerns are addressed
[ ] README, contracts, examples, and release notes are updated
[ ] No confidential, restricted, generated, or accidental binary content is added
[ ] Unverified environments and skipped checks are stated plainly
[ ] Final diff contains no unrelated formatting or local artifacts
```

Reviews may request changes to scope, tests, contracts, compatibility,
documentation, or evidence. Discussion must remain technical and respectful
under the [Code of Conduct](CODE_OF_CONDUCT.md).

---

## 🤝 Review and maintainer decisions

Reviewers evaluate correctness, safety, maintainability, compatibility,
evidence, documentation, and fit with the project's direction. Approval of an
idea does not guarantee acceptance of every implementation detail.

The maintainer may edit, ask to restructure commits, defer, or decline a contribution to protect the
coherence and supportability of the project. Contributors will be credited
through Git history and release notes where appropriate.

---

## 📄 Licensing

By contributing, you agree that your contribution is licensed under the
repository's [Mozilla Public License 2.0](LICENSE) (MPL-2.0). You must have the right to submit every
part of the contribution, including code, tests, data, images, and generated
material.

---

## 👤 Maintainer

Maintained by **Daniele Penza**.

For ordinary contributions, use GitHub issues and pull requests. For sensitive
security matters, use the private channel in [SECURITY.md](SECURITY.md).

---

### Contribution principle

> Make the contract explicit, keep the diff focused, and leave evidence another
> person can reproduce.
