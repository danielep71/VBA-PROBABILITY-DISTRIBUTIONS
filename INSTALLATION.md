<div align="center">

# 📦 Installation and Upgrade Guide

### Install and validate tail-aware probability functions in pure Excel VBA

[![Deployment](https://img.shields.io/badge/Deployment-Source--first-0969da?style=flat-square)](#deployment-model)
[![Validation](https://img.shields.io/badge/Validation-Required-d97706?style=flat-square)](#validation)
[![Security](https://img.shields.io/badge/Security-Review_before_enabling-d73a49?style=flat-square)](SECURITY.md)
[![Version](https://img.shields.io/badge/Version-VERSION_file-6f42c1?style=flat-square)](VERSION)
[![License](https://img.shields.io/badge/License-MPL_2.0-217346?style=flat-square)](LICENSE)

<br>

**Back up · Import one coherent version · Compile · Validate · Preserve caller state**

</div>

---

This guide covers installation, validation, upgrade, recovery, and removal of
**VBA Probability Distributions**.

> [!IMPORTANT]
> VBA source can execute with the user's Office permissions. Review the exact
> source or use a trusted tagged release, follow the organization's macro
> security policy, and never enable macros in an untrusted workbook.

---


**Current evidence state.** The Excel run, grid bindings and export certification, coverage, contract and holdout verdicts, and registered release blockers are generated from committed records in the [README assurance block](README.md#assurance-at-a-glance) and checked by the Accuracy Gate on every change. They are not restated here.

The retained runtime evidence covers 64-bit Office. Do not infer a certified 32-bit environment from the use of pure VBA.

## 🧭 Support baseline

| Item | Requirement |
|---|---|
| Host | Desktop Microsoft Excel with VBA |
| Office bitness | Use only environments actually validated by the release |
| Version identity | Root `VERSION` file and the selected tag/commit |
| Source policy | Exported repository source is authoritative |
| Licence | Mozilla Public License 2.0 (MPL-2.0) |
| Current deployment status | Source-first numerical library; no external numerical runtime is required for normal use. |

Compatibility claims apply only to environments actually certified for the
selected release. Read [README.md](README.md), [CHANGELOG.md](CHANGELOG.md), and
the release notes before installation.

<a id="deployment-model"></a>

## 🎯 Deployment model

The VBA regression suite is a fast contract gate; the external benchmark is the high-precision accuracy authority. Passing one does not replace the other.

Choose one supported model and keep its source identity explicit:

| Model | Use when | Trust boundary |
|---|---|---|
| Embedded source | The component must travel with a workbook or add-in | Destination project contains the reviewed source |
| Tagged source | You build or integrate the component yourself | Tag/commit and exported files define identity |
| Published binary | The project explicitly ships a workbook/add-in asset | Hash, tag binding, and package smoke evidence are required |
| Development source | Focused testing or contribution work | Not a supported release unless the project says otherwise |

Do not combine files from different tags, commits, release assets, local exports,
or copied workbooks.

---

## 📂 Production source package

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 1 | `src/modules/M_STATS_PROBDIST_CORE.bas` | `M_STATS_PROBDIST_CORE` | Shared constants, predicates, guarded arithmetic, and diagnostics |
| 2 | `src/modules/M_STATS_PROBDIST_SPECIALFUNCS.bas` | `M_STATS_PROBDIST_SPECIALFUNCS` | Gamma/beta functions, series, fractions, and inverse kernels |
| 3 | remaining `src/modules/M_STATS_PROBDIST_*.bas` files | matching family modules | Worksheet-visible distribution functions |

Optional material is not part of the normal runtime unless stated otherwise:

| Source | Purpose |
|---|---|
| `tests/M_STATS_PROBDIST_TEST.bas` | Fast deterministic VBA regression and contract tests |
| `benchmark/` | External high-precision evidence tooling; not required at runtime |

Every component is a standard module (`.bas`). The project has no class
modules, user forms or Windows API declarations.

### Complete repository checkout

Use a **Git clone** when you intend to validate, contribute to, or release the
project:

```text
git clone https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS.git
cd VBA-PROBABILITY-DISTRIBUTIONS
```

A GitHub source archive (**Code → Download ZIP**, or the tar/ZIP attached to a
tag) is not a complete maintainer checkout. `.gitattributes` marks repository
plumbing as `export-ignore`, so an archive omits `.github/` (workflows,
`repository-profile.json`, `excel-evidence-policy.json`, `labels.json`),
`.gitattributes`, `.gitignore` and `.editorconfig`, and it carries no Git
history. On such a copy the release-semantics check, the Excel certification
tooling and every history-based gate (committed whitespace, manifest provenance)
fail by design. Do not report that as a repository defect.

A source archive is sufficient when you only need the production modules listed
above for a fresh installation.

### Release bundle

The current release is
[v1.0.1](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/tag/v1.0.1).
Each GitHub Release attaches `VBA-Probability-Distributions-X.Y.Z.zip`, its
`SHA256SUMS` and a build-provenance attestation. The user manual is attached as
a PDF; its SHA-256 is in the release notes, not in `SHA256SUMS`. The bundle holds the production
modules and the regression harness with CRLF line endings, ready for **File →
Import File…**, plus the licence and documentation. Verify it before importing:

```text
sha256sum --check SHA256SUMS
gh attestation verify VBA-Probability-Distributions-X.Y.Z.zip --repo danielep71/VBA-PROBABILITY-DISTRIBUTIONS
```

After extracting, `sha256sum --check MANIFEST.sha256` (inside the bundle folder)
verifies every module and document. On Windows, `Get-FileHash -Algorithm SHA256`
gives the same digests.

### Demo workbook

From v1.0.1 each GitHub Release also attaches the demo workbook,
`Probability-Distributions-Demo.xlsm`: Home, eight worked sheets on the
library and a README sheet, with the production modules embedded. It is a
learning aid, not an installation: to use the functions in your own workbooks,
import the modules as described below. Its SHA-256 is in the release notes, not
in `SHA256SUMS`, together with the acceptance record of that exact file. The
stable link of a version is

```text
https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/releases/download/vX.Y.Z/Probability-Distributions-Demo.xlsm
```

It needs desktop Excel for Windows with macros enabled; only 64-bit Excel 16.0
has been tested. Check its digest before opening it
(`Get-FileHash -Algorithm SHA256 .\Probability-Distributions-Demo.xlsm`), and
follow your organization's macro policy. See
[examples/demo/README.md](examples/demo/README.md#download).

---

## 🚀 Fresh installation

1. Back up the macro-enabled destination workbook.
2. Import CORE, then SPECIALFUNCS, then every distribution-family module from the same source revision.
3. Compile the complete VBA project.
4. Call representative density, cumulative, survival, inverse, moment, and diagnostic functions.
5. If validating source, import the matching test module and run the complete regression harness.

### VBE import procedure

1. Open the destination workbook or add-in and press `Alt+F11`.
2. Select the intended project in Project Explorer.
3. Use **File → Import File…** for each exported `.bas` module.
4. Confirm component names match the repository source.
5. Run **Debug → Compile VBAProject**.
6. Save in a macro-capable format such as `.xlsm`, `.xlsb`, or `.xlam`
   when the project requires executable VBA.
7. Close and reopen the host before the clean-session smoke test.

Do not paste source into arbitrarily named modules when an exported component is
available. VBE attributes, component identity, and line endings are part of a
reproducible source installation.

---

<a id="validation"></a>

## ✅ Validation

A successful import is not sufficient evidence that the installation is correct.

- Run the affected family runner and `Test_STATS_PROBDIST_RunAll`.
- Verify central, support-boundary, invalid-domain, tail, inverse, overflow/underflow, and error-code behavior as applicable.
- For numerical changes, run the external accuracy contracts against independent high-precision references.
- Confirm expected values were not produced by the implementation under test.
- Record exact SHA, Excel/Office environment, reference versions, tolerances, worst discrepancy, and limitations.

### Minimum installation evidence

~~~text
Source tag or full commit SHA:
VERSION:
Files imported:
Excel version/build:
Office bitness:
Operating system:
Compile:
Consumer smoke:
Regression/certification:
Cleanup:
Skipped or unverified:
~~~

Treat a skipped, incomplete, cleanup-failed, or wrong-environment run as not
certified. Static checks and source review do not replace execution in Excel.

---

## ⬆️ Upgrade

Before upgrading:

1. read the complete version-to-version changelog;
2. back up the host and export any local modifications;
3. stop or clean up active component state;
4. identify every required production component;
5. decide whether stored configuration or generated assets are compatible.

- Replace the complete numerical foundation and all affected family modules together.
- Do not combine kernels and wrappers from different commits or releases.
- Review parameterization, error mapping, convergence, and accuracy-contract changes.
- Re-run VBA regression and the external accuracy gate before claiming numerical equivalence.

After replacement, compile and repeat the full installation validation. Do not
claim an upgrade is non-breaking solely because VBA signatures compile.

### Local modifications

A locally modified copy is a fork. Diff it against the old and new exported
source, reapply changes deliberately, and retest. Do not overwrite it and assume
the local behavior survived.

---

## 🧯 Troubleshooting

| Symptom | Check |
|---|---|
| Compile error or missing procedure | Confirm every required component was imported from one version and optional dependencies are present. |
| Ambiguous name | Remove duplicate/legacy modules; do not paste new source beside old components. |
| Behavior differs by workbook | Check caller, active-object, settings namespace, references, locale, and date-system assumptions. |
| 32/64-bit failure | Confirm the tested Office bitness. The modules declare no Windows API calls, so there is no bitness-specific code path. |
| Excel left altered after failure | Run the documented recovery/cleanup path; do not blindly force global state. |
| Security warning | Verify source origin, signature/hash where provided, trusted location policy, and macro settings. |
| Output differs from reference | Confirm exact version, inputs, parameterization, tolerance, environment, and reference independence. |

If recovery is uncertain, save user data separately, close Excel, reopen a clean
session, and reproduce with a minimal sanitized workbook before changing code.

Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md).

---

## 🗑️ Removal

1. Remove all imported distribution-family, special-function, core, and optional test modules.
2. Compile the remaining VBA project and remove worksheet formulas that still call the deleted functions.

Removing files does not automatically remove workbook formulas, Ribbon XML,
registry settings, trusted-location configuration, cached add-ins, shortcuts,
scheduled callbacks, or other integrations. Remove only state the component
owns and document anything intentionally retained.

---

## 🔐 Security and privacy

- Obtain source and assets from the official repository or a verified release.
- Compare the selected tag, `VERSION`, release notes, and any published hash.
- Review VBA before enabling macros.
- Do not test with client, personal, regulated, or confidential workbooks.
- Inspect any workbook you receive with the library for links, connections,
  names, properties, hidden content, and embedded code. From v1.0.1 the
  release attaches the demo workbook: inspect it too.
- Follow organizational macro, add-in, trusted-location, and signing policy.
- Report vulnerabilities through [SECURITY.md](SECURITY.md), not publicly.

---

## 📚 Related documentation

- [README.md](README.md) — capabilities, requirements, and public API
- [docs/PUBLIC_API.md](docs/PUBLIC_API.md#coming-from-excels-functions) — the `K_STATS_` call that replaces each Excel distribution function
- [CHANGELOG.md](CHANGELOG.md) — version history and compatibility
- [CONTRIBUTING.md](CONTRIBUTING.md) — source and validation standards
- [RELEASING.md](RELEASING.md) — maintainer release and provenance procedure
- [SECURITY.md](SECURITY.md) — private vulnerability reporting
- [LICENSE](LICENSE) — Mozilla Public License 2.0 terms

---

### Installation principle

> Install one identifiable source version, compile it, exercise its real host
> behavior, and keep evidence of what was—and was not—validated.
