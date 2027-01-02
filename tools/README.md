# Repository static gates

Generic, Excel-free checks of the repository itself. They complement the
numerical evidence machinery under [`benchmark/`](../benchmark/) and the Excel
regression under [`ci/`](../ci/); they never prove compilation, regression or
accuracy.

Three of the checkers below (`check_committed_whitespace.py`, `check_vba_jumps.py`
and `check_release_semantics.py`) are each proved by their own `--self-test` fixtures,
which also run before the strict accuracy gate through
[`benchmark/test_evidence_tools.py`](../benchmark/test_evidence_tools.py) and are
registered in [`benchmark/verification_depth.json`](../benchmark/verification_depth.json).

| Tool | Checks |
| --- | --- |
| `check_committed_whitespace.py` | No whitespace errors in the committed candidate range (`git diff --check` semantics, read only) |
| `check_closing_keywords.py` | No commit message in the candidate range uses a closing keyword (`closes`, `fixes`, `resolves`) before an issue reference, unless the commit is recorded in `.github/closing-keyword-exceptions.json`; `--list` prints the table for an integration pull request |
| `check_vba_jumps.py` | Every `GoTo`, `GoSub`, `Resume` and `On Error GoTo` target resolves inside its own procedure, across all tracked `.bas`/`.cls`/`.frm` modules |
| `check_release_semantics.py` | `VERSION` is strict SemVer, `CHANGELOG.md` has exactly one `[Unreleased]`, it is the first release section, every release heading reads `## [X.Y.Z] - YYYY-MM-DD`, release headings are ordered and dated, and comparison links match the repository |
| `_gatelib.py` | Shared command-line and report helpers for the checks above |
| `check_binaries.py` | Every tracked binary is an approved `assets/` image or has a reviewed SHA-256 in [`.github/binary-allowlist.json`](../.github/binary-allowlist.json) ([below](#tracked-binaries)); tested by `tests/test_check_binaries.py` |
| `check_machine_names.py` | No tracked file names a machine: a default Windows name, or a line of the local, untracked deny list `.git/info/machine-names` ([#491](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/491)). None holds the path of a user folder either; `<user>` stands for the account ([#633](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/633)) |
| `format_vba.py` | Checks (`--check`) or applies (`--write`) the [VBA source layout](#vba-source-layout), with an optional baseline for modules bound to Excel evidence; its fixtures are [`tests/test_format_vba.py`](../tests/test_format_vba.py) |
| `run_static_checks.py` | Runs every static check with one command and records the run |
| `check_vba_identifiers.py`, `check_vba_calls.py` | Names and calls, read without Excel: an undeclared assignment, a call to a missing procedure, a keyword used as a name, a wrong argument count, a qualified call to a `Private` procedure ([VBA source checks](#vba-source-checks)); their fixtures are unit tests in [`tests/test_check_vba_names.py`](../tests/test_check_vba_names.py) |
| `check_vba_source.py`, `check_vba_conditionals.py`, `check_vba_visibility.py` | The VBA source rules of [VBA source checks](#vba-source-checks); their fixtures are unit tests in [`tests/test_check_vba.py`](../tests/test_check_vba.py), not `--self-test` |
| `vba_lexer.py` | Shared comment, string, continuation and statement lexing for the VBA source checks other than `check_vba_jumps.py` |
| `probe_actionlint.py` | Proves that an actionlint command passes a valid workflow and rejects an invalid one |
| `check_links.py` | Relative links and anchors in every tracked Markdown file (offline); external links with `--external` ([Markdown links](#markdown-links)) |
| `check_doc_commands.py` | Every Python command cited in a tracked Markdown file runs a tracked script, and every option it cites is one the script's argparse parser defines, read from the source without running it (#293); exceptions, each with a reason, are in [`doc_commands_exclusions.json`](doc_commands_exclusions.json); tested by `tests/test_check_doc_commands.py` |
| `check_studies.py` | Every study folder of `benchmark/` has an entry in [`studies.json`](../benchmark/studies.json), with a tracked result file and a cited Excel run, and [`STUDIES.md`](../benchmark/STUDIES.md) is rendered from it (`--write`) (#294); tested by `tests/test_check_studies.py` |
| `check_restated_counts.py` | Fails when `docs/*.md` restates a count held by a record, or when the evidence-rules tables of `CONTRIBUTING.md` and `docs/EXCEL_CERTIFICATION.md` differ (#328); tested by `tests/test_check_restated_counts.py` |
| `traffic_alert.py` | Decides whether the daily traffic snapshot needs an alert issue and writes one that passes Issue triage; run by the alert job of `daily-traffic.yml` ([Traffic alerts](#traffic-alerts)) |
| `link_check_exclusions.json` | Reviewed exclusions of `check_links.py`, each with its reason ([False reports](#false-reports)) |
| `check_ci_test_coverage.py` | Fails when a tracked `test_*.py` file is executed on no pull request ([CI test coverage](#ci-test-coverage)) |
| `excel_runner_watch.py` | Decides whether a failed Excel run may be re-run once as an infrastructure failure, and what the scheduled runner check reports ([Excel/VBA CI](../docs/EXCEL_VBA_CI.md#hardened-runner-set-up)); tested by `tests/test_excel_runner_watch.py` |
| `select_excel_suite.py` | Chooses the fast or full Excel suite level for a pull request, failing closed to full ([Excel/VBA CI](../docs/EXCEL_VBA_CI.md#suite-levels)); tested by `tests/test_select_excel_suite.py` |
| `select_accuracy_checks.py` | Lets the Accuracy Gate skip the expensive proofs only for a positively identified metadata-only change, or for a tree that a full, successful run has already attested ([Verification depth](../docs/VERIFICATION_DEPTH.md)); tested by `tests/test_select_accuracy_checks.py` |
| `check_issues.py` | Read-only audit of open-issue metadata and dependency status that issue forms cannot enforce; run by `issue-triage.yml` |
| `setup_repository.py` | Previews, applies or verifies the repository settings baseline through the `gh` CLI ([Repository settings](#repository-settings)) |
| `requirements-lint-ci.txt` | Hash-locked Ruff and mypy, with mypy's dependencies, and PyYAML for the workflow rule tests, for the Static checks workflow ([Dependency updates](#dependency-updates)) |
| `devbuild/` | Builds the Excel workbook under test from source and verifies its binding to a commit ([below](#building-the-workbook-under-test-devbuild)) |

## Running every static check

One command runs every static check, locally and in
[`.github/workflows/static-checks.yml`](../.github/workflows/static-checks.yml)
on every push to `main` and `release/**`, every pull request to them and every
`v*` tag:

```bash
python3 tools/run_static_checks.py
```

It works on the repository that contains it, from any directory. It runs:

| Check | Command |
| --- | --- |
| `whitespace-self-test`, `vba-jumps-self-test`, `release-semantics-self-test` | Each checker's `--self-test` fixtures |
| `whitespace` | `check_committed_whitespace.py --mode committed` on the candidate range |
| `closing-keywords-self-test`, `closing-keywords` | `check_closing_keywords.py`: its fixtures, then the commit messages of the candidate range |
| `vba-jumps` | `check_vba_jumps.py` on every tracked VBA module |
| `vba-source`, `vba-conditionals`, `vba-visibility` | `check_vba_source.py`, `check_vba_conditionals.py` and `check_vba_visibility.py` on every tracked VBA module |
| `vba-identifiers`, `vba-calls` | `check_vba_identifiers.py` and `check_vba_calls.py` on every tracked VBA module |
| `vba-layout` | `format_vba.py --check` on every tracked VBA module; a committed `tools/vba_layout_baseline.json` would be honoured |
| `release-semantics` | `check_release_semantics.py` |
| `binaries` | `check_binaries.py` on every tracked file ([tracked binaries](#tracked-binaries)) |
| `machine-names-self-test`, `machine-names` | `check_machine_names.py` on made-up names and paths, then on every tracked file |
| `release-bundle-self-test` | `.github/scripts/build_release_bundle.py --self-test` |
| `markdown-links` | `check_links.py`: relative links and anchors in every tracked Markdown file |
| `doc-commands` | `check_doc_commands.py`: the commands cited in every tracked Markdown file |
| `study-index` | `check_studies.py`: every study folder of `benchmark/` is in the generated index |
| `restated-counts` | `check_restated_counts.py`: no record-held count copied into `docs/*.md` |
| `python-tests` | `python -m unittest discover -s tests`: every Python test under `tests/` |
| `ruff` | `python -m ruff check .`, restricted by [`ruff.toml`](../ruff.toml) to syntax errors and pyflakes rules |
| `mypy` | `python -m mypy`: strict type checking of `tools/` and `.github/scripts/`, configured in [`mypy.ini`](../mypy.ini) |
| `actionlint` | `actionlint -config-file .github/actionlint.yaml` on every workflow |
| `actionlint-probe` | `probe_actionlint.py` with the same actionlint command: a valid workflow must pass, and one with an unknown key and an undefined expression context must fail with both findings, so an invocation that checks nothing cannot pass |

Every check runs even when an earlier one fails. The run writes, under
`test-results/static-checks/`:

- one `<check>.log` per check, with its command and output;
- `report.json`: the commit, whether the working tree is dirty, the pull request
  head, the Python version and platform, the SHA-256 of every tracked file (its
  working-tree bytes), and each check's command, status and exit code;
- `summary.md`, the Markdown summary, followed by the summaries of the
  whitespace, VBA-jump and release-semantics checks.

The checks still write their own evidence to `test-results/`
(`committed-whitespace.json`, `vba-jumps.json`, `release-semantics.json`, their
`.md` summaries, `ruff.txt`, `mypy.txt` and `actionlint.txt`). The exit code is
1 when any check failed.

Options:

- `--strict` fails a check whose tool is missing instead of skipping it. CI
  passes it. Without it, a missing Ruff, mypy or actionlint is reported as
  `SKIP` and the run says so. Install Ruff and mypy with
  `python3 -m pip install --only-binary=:all: --require-hashes -r tools/requirements-lint-ci.txt`.
- `--head REV` and `--base REV` set the committed-whitespace range (default:
  `$CANDIDATE_SHA`, else `HEAD`; `$BASE_SHA`, else none).
- `--pr-head SHA` records the pull request head (default: `$PR_HEAD_SHA`).
- `--actionlint PATH` uses that executable and never one on `PATH` (default:
  `$ACTIONLINT`, else `PATH`). CI passes its checksum-verified download.
- `--summary FILE` also appends the summary to `FILE`, such as
  `$GITHUB_STEP_SUMMARY`.

The run covers the repository only: it compiles no VBA, runs no Excel and
certifies no figure.

### Adding a check

Add one `Check(name, command)` entry to the list returned by `checks()` in
[`run_static_checks.py`](run_static_checks.py). The command runs from the
repository root, and a nonzero exit code fails the check. Optional fields:
`missing` (why its tool is unavailable: the check is skipped, or fails under
`--strict`), `output` (a file that also receives its output) and `summary` (a
Markdown file it writes, added to the run summary). Then add the name to
`test_every_static_check_is_listed` in
[`tests/test_run_static_checks.py`](../tests/test_run_static_checks.py). The
workflow needs no change unless the check needs a new tool installed. A new
`tests/test_*.py` file needs no entry: `python-tests` discovers it.

## CI test coverage

`check_ci_test_coverage.py` fails when a tracked `test_*.py` file does not run
in CI on every pull request. It runs on every event in the Accuracy Gate's
`Select accuracy proofs` job, after `python -m unittest discover -s tests`, and
its live check and fixtures (`tests/test_ci_test_coverage.py`) are registered in
`benchmark/verification_depth.json`.

The checker is deliberately conservative: it recognizes a few step shapes and
reports everything else, so an ambiguous step has to be restructured. A file
counts as run when either of these executes it:

- a `run:` step of a workflow whose `pull_request` trigger has no path filter,
  no `branches-ignore` and no negative (`!`) branch pattern, and whose
  `branches`, if any, include the default branch.
  The step must use the default or `bash` shell and must not be
  `continue-on-error`. Every line must be recognized: blank lines, comments, a
  top-level `cd <dir>`, plain commands (redirections and leading assignments
  allowed), and `python`/`python3` running `<file>`,
  `-m unittest <file or module>` or `-m unittest discover`. One other line
  withholds credit from the whole step: a command list, a pipeline, a subshell,
  a substitution, a heredoc, a loop, `exit`, `set +e` or another `if`.
  unittest counts only modules that define a `unittest.TestCase`, and discovery
  only inside packages without a `load_tests` hook.
- an entry of a runner list that such a step invokes. Only
  `benchmark/test_evidence_tools.py` is registered, and its `--checks-only`
  filter is applied. `benchmark/refresh_evidence.py` is not registered: CI never
  runs it.

A run gated by the accuracy-proof selection counts only if
`select_accuracy_checks.py` does not treat a change to that test file as
metadata-only. Two gates are recognized:

- `if: needs.select.outputs.full == 'true'`;
- the `then` branch of a single
  `if [[ "$VAR" == "true" ]]; then` ... `else` ... `fi` block, where `VAR` is
  bound exactly to `${{ needs.select.outputs.full }}`. The `else` branch does
  not count. The operand must be double-quoted (`"$VAR"`, `"${VAR}"` or the
  expression itself) and compared with `true` by `==` or `=`, in `[[ ]]` or
  `[ ]`. The gate is matched on the raw line, so quoting that stops expansion,
  such as `'$VAR'`, is reported rather than credited.

Otherwise a job or step `if:` counts only when it is exactly `always()`,
`success()` or `!cancelled()`. A job gets no credit when a job it needs has any
other condition. A step that may rebind the selection variable gets none either:
`VAR=`, `export`, `declare`, `read`, `printf -v`, `${VAR:=...}` and `unset` all
count as rebinding. The report names each withheld step and the reason.

**Threat model and limits.** The guard catches a test file that no CI step runs
by accident: a new file nobody listed, a renamed one, or a step that silently
skips it. It does not try to defeat a deliberately misleading workflow; review
does that. Anything outside the recognized shapes is reported rather than
credited. Its failure mode is therefore a false report, which you resolve by
simplifying the step, never a false pass. Workflows are read with a small parser for block-style YAML; a
construct outside it is an error (exit 2), not a pass.

To add a test, add a benchmark test to the `commands` list in
`benchmark/test_evidence_tools.py`. Put a `unittest` module under `tests/`,
where discovery picks it up; its file and package names must be Python identifiers, because discovery silently skips any other name. `EXEMPT` in the checker takes a path and a reason.
I keep it empty; the checker reports an exemption that is stale or already
covered.

```bash
python3 tools/check_ci_test_coverage.py --root .
python3 -m unittest discover -s tests
```

## Repository settings

[`setup_repository.py`](setup_repository.py) compares the live GitHub settings
with the baseline in
[`docs/repo_governance/repository-settings.json`](../docs/repo_governance/repository-settings.json):
visibility, merge methods and repository features, the five security features,
six GitHub Actions settings, and the five repository rulesets with their required checks and allowed merge
methods. [SETTINGS.md](../docs/repo_governance/SETTINGS.md) explains each
value. It calls the REST API through an authenticated `gh` CLI and needs
the documented minimum, Python 3.11; it refuses older interpreters.

```bash
python3 tools/setup_repository.py                  # preview: differences and the plan; read-only
python3 tools/setup_repository.py --verify \
  --evidence settings-{date}.json                  # read-only; exit 1 on drift
python3 tools/setup_repository.py --apply          # writes the plan, then reads everything back
```

- **Preview** (the default) lists every difference and the writes that would
  remove it. **Verify** reads the same state and exits with status 1 on any
  difference, including a value GitHub does not report to the token in use.
  The exception is an Actions setting it cannot read: that is reported as a
  `NOTE` (not verified) and does not fail the run. Neither writes.
- **Apply** needs administrative access and refuses to run unless the
  repository's visibility already matches the baseline (the tool never
  changes visibility) and, before it writes a ruleset, every required check
  has succeeded on the default-branch HEAD. Replacing a ruleset that exists
  under a baseline name also needs `--update-existing`, because the whole
  ruleset is replaced. There is no automatic rollback; rerun the preview after
  a failure.
- `--evidence PATH` writes a JSON record of every managed value as observed,
  with the check time, the baseline's SHA-256 and the result (`VERIFIED` or
  `DRIFT`). `{date}` in the path becomes the UTC date.
- Rulesets outside the baseline are named as notes and never changed.
- When the `vulnerability-alerts` endpoint cannot be read, enabled Dependabot
  security updates count as proof that alerts are on, because GitHub allows
  them only with alerts; the record names that source.
- Dependabot security updates are read from `automated-security-fixes`, the
  only endpoint that reports a pause. Paused updates are recorded as
  `"on (paused)"` and are drift, with a note on how to resume them; `--apply`
  cannot resume them, so its read-back fails. When that endpoint cannot be
  read, `security_and_analysis` gives the state and the record says the
  paused state is unknown.
- A private baseline that turns on private vulnerability reporting, secret
  scanning or push protection is refused: GitHub offers them free only on
  public repositories.
- The Actions settings (enabled, full-SHA pinning, default token permissions,
  approval of pull requests by Actions, the outside-contributor approval
  policy and retention) are read and reported, never written. An endpoint that
  cannot be read is a note, not drift.

Change a setting by editing the baseline in a pull request, then apply it.
A change made in the GitHub settings first shows up as drift. The fixtures in
[`tests/test_setup_repository.py`](../tests/test_setup_repository.py) run
offline, through the static-check runner's `python-tests` check, against API responses recorded from this
repository on 2026-11-02 and copies of them changed to show drift.

## VBA source checks

Five checks read every tracked `.bas`, `.cls` and `.frm` file: the library
modules in `src/modules/`, the modules of the Explorer workbook in `src/workbook/`,
the test module in `tests/`, and the exporters and probes under `benchmark/`. `run_static_checks.py` runs them; each also runs on its
own, for example `python3 tools/check_vba_source.py`. Their positive and
negative fixtures are in [`tests/test_check_vba.py`](../tests/test_check_vba.py)
and, for the two checks of names and calls,
[`tests/test_check_vba_names.py`](../tests/test_check_vba_names.py).
They share the lexer in `vba_lexer.py`, so a keyword in a comment (`'Declare`,
`Rem Public Sub`), in a continued comment or in a string literal is never read
as code.

| Check | Enforces |
| --- | --- |
| `check_vba_source.py` | Each component in `src/modules/`, `src/workbook/` or `tests/` (no subdirectories) or under `benchmark/`; its file name starts with `M_STATS_PROBDIST_` (a document module of `src/workbook/` keeps its Excel name: `ThisWorkbook` or a sheet code name starting with `sh`), has at most 31 characters and equals its one `Attribute VB_Name`, unique ignoring case; a `.bas` export starts with that line; ASCII only; `Option Explicit`; `Option Private Module` in the modules of `OPTION_PRIVATE_REQUIRED` and never in a module that declares a `Public K_STATS_` procedure; no `Public K_STATS_` procedure in `src/workbook/`, which the public-API freeze does not read; no `Option Base`, tab or trailing white space; closed string literals; LF in the Git index with CRLF checkout (`git ls-files --eol` and the `vba-source` attribute of `.gitattributes`) |
| `check_vba_conditionals.py` | `#If`, `#ElseIf`, `#Else`, `#End If` and module `#Const` evaluated in three compilation environments: VBA6 Win32, VBA7 Win32 and VBA7 Win64. An unknown symbol, an unbalanced block, or a malformed, duplicate or non-Boolean `#Const` fails. Every `Declare` reachable under VBA7 is `PtrSafe` |
| `check_vba_visibility.py` | Every procedure and module-level declaration states `Public` or `Private` (`Global` counts as `Public`), and `Friend` appears only in a class module. No public name (procedure, `Const`, `Enum`, `Type`, variable or `Declare`) is declared twice in one standard module or in two standard modules of a collision group, in an environment they share |

**Option Private Module.** I require it in `M_STATS_PROBDIST_CORE` and
`M_STATS_PROBDIST_SPECIALFUNCS`, the internal numerical layers: their
`Public PROB_*` routines are shared across the project but stay out of the
worksheet Function Wizard and out of other projects. The four modules that
declare the `K_STATS_*` worksheet functions must not have it, because it would
hide those functions. Today the two internal layers have it, as does the workbook
module `M_STATS_PROBDIST_REGISTER`; the test module, the workbook modules and
the benchmark exporters are neither required nor forbidden to have it. A path in `OPTION_PRIVATE_REQUIRED` that is no longer a
tracked component fails the check, so a rename cannot drop the rule silently.

**Compilation environments.** The symbols are Microsoft's compiler constants:
`VBA6` (True under VBA7 too), `VBA7`, `Win16` (always False here), `Win32` (True
on 64-bit Windows too), `Win64` and `Mac` (always False here). A module `#Const`
is defined from its line on, in the environments that reach it, and its value
may use the compiler constants and the module's earlier `#Const` symbols. A
condition is evaluated only in the environments that can enter its branch:
inside the enclosing active branch and, for an `#ElseIf`, before any branch of
its block was taken. A `#Const` defined inside a branch can therefore be used
within that branch. A symbol undefined in an environment that evaluates it
fails, although VBA would read it as `Empty`: a
project-level conditional-compilation argument is invisible in an exported
module, and the check fails closed rather than guess.
`M_STATS_PROBDIST_CORE` uses `#Const PROB_WRITE_STATUS_BAR = False`, and
`benchmark/M_STATS_PROBDIST_ACCURACYEXPORT.bas` uses `#If Win64`. No module
contains a `Declare` statement today.

**Collision groups.** One group, `one VBA project` (`COLLISION_GROUPS`), holds
every standard module under `src/modules/`, `src/workbook/`, `tests/` and
`benchmark/`. The Excel
regression imports the production and test modules into one workbook
(`regression_sources` in
[`.github/excel-evidence-policy.json`](../.github/excel-evidence-policy.json)),
each exporter or probe is imported into a workbook that already holds the
production modules, and the main-grid manifest binds production, test, exporter
and study modules together. One group is the superset of every import set, so
no combination of them can raise *Ambiguous name detected*. `Enum` members and
private names are not compared, and class-module members are not in the
project's global namespace. `benchmark/check_public_api.py` remains the freeze
of the `K_STATS_*` signatures; this check keeps no inventory of its own.

**Names and calls.** These two checks find, without Excel, three kinds of
error that otherwise appear only when Excel compiles the project on the runner:
a misspelled or undeclared name, a call to a procedure that does not exist, and
a call with the wrong arguments. Both read each module once per compilation
environment, so a declaration in an inactive `#If` branch never satisfies an
active one.

| Check | Enforces |
| --- | --- |
| `check_vba_identifiers.py` | Every name a procedure assigns (`=`, `Set`, `For`, `For Each`, `LSet`, `RSet`) is declared: a parameter, a local, a module-level name, the procedure's own name or a public name of a standard module. Every statement call, `Name args` or `Call Name(args)`, names a procedure that exists. No procedure, parameter, variable, constant, `Enum`, `Type` or `Declare` is named like a VBA keyword; `Scale` is on that list because a parameter of that name once stopped the project from compiling. A statement the check cannot read is a finding |
| `check_vba_calls.py` | For a call that resolves to a procedure of the project, as a statement or inside an expression: the number of arguments, counting `Optional` parameters, a `ParamArray` and arguments passed by name; a named argument the procedure does not declare; a qualified call, `Module.Name`, to a `Private` procedure of another module |

One name is accepted although it is on the keyword list: the local `Base` in
`M_STATS_PROBDIST_SPECIALFUNCS`. It is in the released v1.0.0 source, which
Excel compiled: VBA reserves `Base` only after `Option`. It stays: the routine
is the generated block of `benchmark/gamma_route_study/b64_route_vba.py`, which
a frozen study binds byte for byte. `ACCEPTED_KEYWORD_NAMES` names the file and
the reason, and a test fails when the name leaves the source.

What the two cannot see:

- a member call (`obj.Method`, `.Add x` in a `With` block), a call inside an
  expression to a name that does not exist, a `Property` procedure, a
  `Declare` and a built-in function are not resolved;
- argument types are not checked, only their number and names;
- every tracked module is read as one project, as for the collision group
  below. A production module that called a procedure defined only in a
  benchmark exporter would pass here and fail in Excel;
- an expression's value, an overflow or a wrong formula: these remain the work
  of the Excel regression.

What these checks cannot prove:

- they neither compile nor run VBA; the first three resolve no call;
- they model the three environments statically, not on a 32-bit or 64-bit
  host, and do not prove that a `Declare` uses the right argument widths;
- `check_vba_jumps.py` keeps its own lexer and reads both branches of an `#If`
  together rather than per environment.

## Tracked binaries

A binary file cannot be reviewed in a diff, and a workbook can carry VBA
macros. `check_binaries.py` therefore admits a tracked binary only by an
approved path or by a reviewed SHA-256:

```bash
python3 tools/check_binaries.py
```

It reads every regular file in the Git index (in CI, the checked-out commit)
and treats a file as binary when [`.gitattributes`](../.gitattributes) unsets
its `text` attribute (the `office-doc`, `opaque` and `vba-form-bin` macros) or
its content contains a NUL byte. It prints every binary it allowed, with its
SHA-256, and fails on:

- a binary that is neither an approved image nor in the allowlist;
- an allowlisted file whose SHA-256 differs from the recorded one, whatever it
  now contains;
- an allowlist entry for a file that is not tracked;
- a NUL-containing file that `.gitattributes` does not declare binary. Git may
  rewrite the line endings of such a file, so an allowlist entry does not admit
  it: add a binary rule to `.gitattributes` first;
- an allowlist that is not valid JSON, or an entry without a 64-digit lowercase
  `sha256` and a non-empty `reason`.

The approved path is narrow on purpose: a `.png`, `.jpg` or `.jpeg` file
directly in `assets/` (the README and social-preview images), whose bytes start
with the signature of that format, so a renamed workbook or archive does not
pass as an image. Every other binary needs an entry in
[`.github/binary-allowlist.json`](../.github/binary-allowlist.json), by digest,
so that any new version of it fails until someone reviews it. Since v1.0.1
the list holds one entry, the macro-free Explorer template
`src/workbook/PROBDIST_Template.xlsx`; the earlier demonstration workbook was
removed before v1.0.0.

The digest is the SHA-256 of the blob Git stores. Git applies no line-ending
conversion to a file declared binary, so it equals the SHA-256 of the
checked-out file. The allowlist is read from the index too: stage a change
before checking it.

To add or update a binary after reviewing it:

1. For the workbook, open it with macros disabled and inspect its VBA project
   and any external links before trusting the new version.
2. Stage the file and run the check. The failure prints the file's current
   SHA-256 and the entry to write.
3. Set that `sha256` in `.github/binary-allowlist.json`, update the `reason`
   (why the file is tracked and what was reviewed), and commit both in the same
   pull request, so the digest change is reviewed with the file.

Remove the entry when you remove the file.

## Traffic alerts

The *Daily traffic export* workflow (`daily-traffic.yml`) has two jobs. The
traffic job holds the analytics token, runs no repository code, and pushes the
CSV history to the `traffic-history` branch. The alert job then runs
[`traffic_alert.py`](traffic_alert.py) on that history, with no environment and
only the workflow token. It opens at most one issue per snapshot when:

- the 14-day views at least double and grow by 100 or more;
- stars or forks increase;
- a referrer never seen before brings at least 5 views.

Clones never raise an alert, because every workflow checkout counts as a clone;
the alert still shows them. The issue carries the issue form's assignee, the
`P3` and `repository` labels and the open milestone with the earliest due date
after the snapshot. Its body has a target end date a week out (always before
that due date) and a dependency section, so Issue triage accepts it.
[`tests/test_traffic_alert.py`](../tests/test_traffic_alert.py) holds the
fixtures, including an alert checked by `check_issues.py`.

```bash
python3 tools/traffic_alert.py --data <traffic-history>/data \
  --milestone-due YYYY-MM-DD --output alert.json
```

## Python versions

CI runs one exact Python, `3.12.16`. Each workflow that sets up Python defines
it once, as `PYTHON_VERSION` in its top-level `env`, and every
`actions/setup-python` step reads `${{ env.PYTHON_VERSION }}`:
[`static-checks.yml`](../.github/workflows/static-checks.yml),
[`accuracy-gate.yml`](../.github/workflows/accuracy-gate.yml),
[`release.yml`](../.github/workflows/release.yml),
[`issue-triage.yml`](../.github/workflows/issue-triage.yml),
[`link-check.yml`](../.github/workflows/link-check.yml),
[`daily-traffic.yml`](../.github/workflows/daily-traffic.yml) (its alert job),
[`demo-explorer.yml`](../.github/workflows/demo-explorer.yml),
[`demo-shell.yml`](../.github/workflows/demo-shell.yml)
and the five study workflows (`gamma-cache-study.yml`,
`gamma-kernel-profile.yml`, `gamma-pair-study.yml`,
`gamma-recurrence-study.yml` and `gamma-scalar-study.yml`).
To move to a new patch release, change all thirteen together; first confirm that
[actions/python-versions](https://github.com/actions/python-versions) publishes
it for `ubuntu-24.04` x64. The Accuracy Gate's reference wheels
(`benchmark/requirements-ci.txt`) are pure Python, so a patch release does not
change them. I run the issue audit on the same version as its tests rather than
on a newer series, so the audited and the tested interpreter are the same.
`tests/test_python_versions.py` fails if a workflow uses a floating or literal
version, or if the workflows disagree.

Five jobs run on the runner image's own `python3` and set up no Python. Two run
short inline scripts: *Keep milestones issue-only* runs no action at all by
design, and the traffic job of the daily traffic export keeps third-party code
out of the job that holds its analytics token. Three run a tracked tool that
needs only the standard library: the suite selection of the Excel regression
(`select_excel_suite.py`) and the two jobs of the Excel runner watch
(`excel_runner_watch.py`).

The minimum Python is **3.11**: every tool under `tools/` and `.github/scripts/`
and every test under `tests/` runs on it, using the standard library only (the
Accuracy Gate's reference stack is pinned separately, on the CI version). I
chose 3.11 because it is the oldest CPython series that still receives security
fixes; 3.10 reached end of life in October 2026. The non-required job
*Minimum Python (3.11, not required)* in `static-checks.yml` runs
`run_static_checks.py` on `MINIMUM_PYTHON_VERSION` (`3.11.18`): every check that
needs no installed tool, the unit tests included. `mypy.ini` (`python_version`)
and `ruff.toml` (`target-version`) check the code against the same floor.

## VBA synchronization

`Sync-PROBDIST-VBA.ps1` imports the VBA source into a workbook in desktop
Excel, through the VBA project object model. It changes code only: it writes
no cell, formula, name, format or sheet. It needs Windows desktop Excel with
*Trust access to the VBA project object model* enabled (File > Options >
Trust Center > Trust Center Settings > Macro Settings) and a VBA project that
is not password-locked. Its comment-based help (`Get-Help
.\tools\Sync-PROBDIST-VBA.ps1 -Full`) gives every option.

| Start | Does |
| --- | --- |
| Double-click `Sync-PROBDIST-VBA.cmd` | Saves [`src/workbook/PROBDIST_Template.xlsx`](../src/README.md) as `test-results/Probability-Distributions-Development.xlsm`, replacing it, and imports the development components into it |
| Drop a workbook on `Sync-PROBDIST-VBA.cmd` | Synchronizes that workbook as it is; asks production or development, and whether to replace the ThisWorkbook code |
| Drop a workbook on `Sync-PROBDIST-VBA-Downloads.cmd` | Asks for a folder (default: Downloads) and imports only the modules found there, for example modules downloaded to test a pull request; the repository is not changed |

The components come from the folders, not from a list:

- **Production**: the library modules `src/modules/*.bas`, the modules of the
  Explorer workbook `src/workbook/*.bas`, and the code of ThisWorkbook,
  `src/workbook/ThisWorkbook.cls`.
- **Development**: the production components and the regression module,
  `tests/M_STATS_PROBDIST_TEST.bas`.

A standard module is removed and imported again; a document module keeps its
workbook object and only its code is replaced. A file from a folder is
identified by the `Attribute VB_Name` it declares, never by its file name; a
standard module that the repository does not have is imported when its name
starts with `M_STATS_PROBDIST_`. Before it changes an existing workbook the
script saves a copy beside it and removes the copy after a successful save.
Exit codes: 0 synchronized, 2 cancelled or nothing to import (the workbook
is not changed), 1 failed (the workbook is closed without saving).

The `Distribution Explorer` workflow runs `ci/Test-SyncWorkbook.ps1` on the
Excel runner: it builds a production workbook from the template, opens it with
macros enabled and checks its modules, the function registration and an
Explorer result, then synchronizes the same workbook as a development
workbook and checks that the regression module was added.

## Building the workbook under test (`devbuild/`)

`devbuild/` builds the Excel workbook under test from the modules that
`.github/excel-evidence-policy.json` lists, without Excel and without Trust
access to the VBA project object model, and checks the result against its
manifest.
[`docs/EXCEL_VBA_CI.md`](../docs/EXCEL_VBA_CI.md#building-the-workbook-under-test-from-source)
describes the workbook, the stamp, the manifest and the bindings.

| File | Does |
| --- | --- |
| `devbuild/vba_project.py` | Writes `vbaProject.bin` from [MS-OVBA] and [MS-CFB] (compressed source, `dir`, `PROJECT` and `PROJECTwm` streams, no p-code), and reads it back |
| `devbuild/build_workbook.py` | Builds the `.xlsm` with the commit stamp and writes its SHA-256 manifest |
| `devbuild/verify_workbook.py` | Reports the binding of a workbook to its commit and sources: `VERIFIED`, `FAIL` or `UNVERIFIED` |

[`tests/test_build_workbook.py`](../tests/test_build_workbook.py) holds their
fixtures, and the `python-tests` check runs them.

## VBA source layout

[`format_vba.py`](format_vba.py) states the layout of every tracked `.bas`,
`.cls` and `.frm` module under `src/modules/`, `src/workbook/`, `tests/` and
`benchmark/`:

1. CRLF line endings, one final line ending and no blank lines at the end of the
   file;
2. no trailing white space;
3. indentation with spaces: each tab of a line's indentation becomes four spaces;
4. procedure declarations (`Sub`, `Function`, `Property Get/Let/Set`, with any
   `Public`, `Private`, `Friend` or `Static`), their `End` statements and labels
   such as `Err_Handler:` start in column one;
5. exactly one blank line after each procedure's `End` statement, before the
   next procedure, its comment banner or a section banner.

Every other line keeps its indentation. That covers this repository's indented
comment headings inside procedures (`'Declare`, `'Invert`, ...) with their
statements indented under them, the documentation banner after a declaration,
continuation lines and blank lines inside procedures and between module-level
declarations. A physical line carried over by a continuation (a line ending in
white space and `_`, in code or in a comment) is never moved, and no blank line
is added to or removed from a logical line: after `End Sub ' note _`, the
blank line waits until the continued comment has ended, and a blank line that
ends a continuation stays, even at the end of the file. String literals, comments and the header the VBE
writes (`VERSION`, `BEGIN ... END`, `Object` and `Attribute` lines) are never
changed; statement keywords followed by a colon (`Else:`, `Loop:`) are not
labels. The tests prove, on the text of every tracked module and on every
synthetic case, that formatting leaves the token stream (everything but white
space and line layout) and the logical lines and statements read by
[`vba_lexer.py`](vba_lexer.py) unchanged.

The rule after a procedure's `End` was two blank lines until #516 and is one
now, as the house style asks. The rewrite of the tracked modules changed white
space only: `benchmark/vba_code_identity.py` proved every module's code
identical to the commit Excel executed, so the certification is carried (#301).

```bash
python3 tools/format_vba.py --check            # every tracked module, with the baseline if the file exists
python3 tools/format_vba.py --check --no-baseline
python3 tools/format_vba.py --write src/modules/M_STATS_PROBDIST_CORE.bas
```

Every module is bound by hash to the Excel certification record or the
observation manifest. A layout-only rewrite keeps the certification when
`benchmark/vba_code_identity.py --from COMMIT` proves the code identical to the
executed commit (#301); otherwise reformat a module only inside an Excel
evidence wave. A module bound to evidence that cannot be rewritten yet can be
listed in a committed `tools/vba_layout_baseline.json` (`{"schema_version": 1,
"files": [...]}`, sorted paths), which the check ratchets: a module out of layout
that it does not list fails, a listed module that is in layout fails until its
entry is removed, and a listed path that is not a tracked module fails. The
file is absent while every module is in layout. For a wave, the runner needs no
manual VBE re-import: dispatch a full export of the Excel VBA Regression
workflow and apply its artifact with `benchmark/apply_excel_export.py`, as
[Automated fresh export](../docs/EXCEL_CERTIFICATION.md#automated-fresh-export)
describes. Exit codes: 0 pass,
1 a module or baseline entry fails, 2 an unreadable or malformed baseline.

## Markdown links

`check_links.py` reads every tracked `*.md` file. Offline, on every change
through the `markdown-links` check, it fails when:

- a relative link (Markdown, or an HTML `href`/`src` attribute) names a missing
  or empty file, a path outside the repository or a root-relative path; paths are
  URL-decoded first, so `my%20file.md` names `my file.md`, and character
  references are decoded, so `notes&amp;examples.md` names `notes&examples.md`,
  and backslash escapes are honoured, so `notes\).md` names `notes).md`;
- a fragment names no anchor of the target Markdown file. Anchors are the
  heading slugs GitHub generates from the rendered heading (lower case;
  punctuation and emphasis delimiters dropped, so `__API__` gives `api` while
  `snake_case` keeps its underscore; emoji dropped but their spaces kept;
  duplicates suffixed `-1`, `-2`, ...) and explicit `<a id>`/`<a name>` anchors.

Links inside fenced code blocks, indented code blocks (following CommonMark,
relative to the enclosing list item), code spans (including spans that continue
over line breaks) and HTML comments are ignored, and so is text that only looks
like a link, such as `\[text](path)`. Headings inside HTML comments create no
anchor. Blockquote (`>`) and list-item markers are read before fences and
headings, so `> ~~~` opens a fence and `- ## Title` is a heading. External links,
including this repository's wiki and issues, are not requested offline.

### False reports

The checker approximates GitHub's Markdown renderer; it is not a full
CommonMark parser. Where the rendering is ambiguous it accepts rather than
reports: a heading's slug with its `_` emphasis left in place is accepted too,
and lines that may be indented code are skipped. If it still reports a link
that GitHub renders correctly (or does not render as a link at all), do not
change the parser for it: add a reviewed entry to
[`link_check_exclusions.json`](link_check_exclusions.json), with the Markdown
file, the link exactly as the report prints it, and the reason:

```json
{
  "schema_version": 1,
  "exclusions": [
    {"path": "docs/EXAMPLE.md", "link": "notes.md#anchor", "reason": "Why GitHub renders this correctly"}
  ]
}
```

An entry that no longer matches a report fails the check as a stale exclusion,
and an entry without a path, link or reason is rejected, so the list only
holds live, explained exceptions. It is empty today.

The [Link check](../.github/workflows/link-check.yml) workflow runs
`check_links.py --external` weekly and on demand. It is not a required check
and never runs on pull requests. Each external link is requested once, with
timeouts and two retries. A wiki page is requested as its raw Markdown, which
answers 404 when the page is missing. HTTP 403, 429 and 5xx answers and network
failures are warnings, because rate limits, bot protection and outages say
nothing about the link; any other non-2xx answer fails the run. Links that are
deliberately not requested are listed, with their reason, in `UNCHECKED` in
`check_links.py`: currently the code-scanning alert pages, which only signed-in
users with write access can open.

Fixtures for every rule are in
[`tests/test_check_links.py`](../tests/test_check_links.py). To check the
external links locally:

```bash
python3 tools/check_links.py --external --repository danielep71/VBA-PROBABILITY-DISTRIBUTIONS
```

## Dependency updates

Dependabot checks the GitHub Actions pins, `benchmark/requirements-ci.txt`
(mpmath and SymPy), and `tools/requirements-lint-ci.txt` (Ruff, mypy, PyYAML and mypy's
dependencies, in one grouped pull request) weekly. Updates
are assigned to the maintainer with priority P3 for initial triage; raise the
priority when a security advisory or other material risk requires it. Review
and merge remain manual. Pull requests carry no milestone: during PR triage,
link each one to an issue and set the milestone on that issue
([`ISSUE_LABELS.md`](../docs/repo_governance/ISSUE_LABELS.md)).

Both CI Python environments install wheels with `--require-hashes`. Review
version and SHA-256 changes together, compare hashes with PyPI's release
metadata and the downloaded wheel, and retain a complete pinned dependency
closure. Reference-library changes require the full assurance and numerical
gates; do not rewrite committed observations to accommodate a dependency bump.
The lint lock lists, for Ruff, mypy and each of mypy's dependencies, the hash of
every file PyPI publishes for the pinned release (every wheel and the sdist),
checked against PyPI's release metadata; CI installs the Ubuntu x86-64 wheels
with `--only-binary=:all: --require-hashes`. The lock must hold mypy's complete
dependency closure: `--require-hashes` refuses any package it does not list. actionlint is separately version- and checksum-pinned in the static
workflow and needs a reviewed manual update.

The optional gmpy2/MPFR and R/Rmpfr research tools are outside these CI locks;
retain their recorded versions with study evidence when rerunning them. The VBA
library itself has no downloaded package dependencies. CodeQL analyzes Python,
JavaScript and Actions, not VBA; a successful analysis run is not proof that
there are no open findings.

## Provenance

These four files were imported **verbatim** from the portfolio template, by the
same author, at commit `b903fe4` (template v1.3.0). Fix defects upstream and re-import, so the
copies stay identical to a published template revision.

| File | SHA-256 at import |
| --- | --- |
| `_gatelib.py` | `3af45805f46a1a2535e4be9a334e79c49a05228338e4763e056fe076844c1289` |
| `check_committed_whitespace.py` | `b4b252922567f16bcaea31aa4a3a028289dad7cd7364a65dae85cd5a9a3d98ce` |
| `check_vba_jumps.py` | `fe261b957442551dff8394522de875c8ecc57ad778ae9af9d41da58061efc17e` |
| `check_release_semantics.py` | `94ee669082474da390d685f706c124fff53b9b67d6880cea67e8b92dcf602381` |

**Local divergence (#293).** `check_release_semantics.py` is no longer identical to the template: it also reports a release section above `## [Unreleased]` and a malformed release heading (one the parser used to skip), each proved by its own `--self-test` fixture. Its SHA-256 here is `4cc1f6cb958ac08c72a35ba29de5e6ab5957dff456f8914634394bf21c2856b0`. Porting the two rules to the template, then re-importing the file verbatim, is follow-up work.

`check_doc_commands.py` is adapted, not imported verbatim, from the same template's `tools/check_doc_commands.py` at commit `d579a15` (MPL-2.0, same author): its docstring lists what changed for this repository.

`check_release_semantics.py` reads a single field, `repository`, from
[`.github/repository-profile.json`](../.github/repository-profile.json); it uses it
to validate changelog comparison links. That file deliberately records nothing
else; the repository settings baseline is a separate file,
[`docs/repo_governance/repository-settings.json`](../docs/repo_governance/repository-settings.json).
This repository has **not** adopted the template contract, a template
profile or the template's directory layout, and the file must not be read as
claiming any of them. The template's release-history policy applies only to the
template repository itself and is not imported: the checker inspects history
only when the profile sets `"mode": "template"`, so the merge commits that
`Protect main` requires are never reported here.
[`tests/test_release_history_scope.py`](../tests/test_release_history_scope.py)
fails if that changes.

### Adapted from the repository template at `9ff7670`

These files adapt a template solution to this repository's own names, checks and
layout; they are not verbatim copies.

| File | Adaptation |
| --- | --- |
| `run_static_checks.py` | The runner of `tools/check_repository.py`: every check runs, per-check logs, `report.json` (commit, dirty state, pull request head, tracked-file SHA-256), Markdown summary and `--strict`. The check list is this repository's own. |
| `tests/test_run_static_checks.py` | The approach of `tests/test_check_repository.py`: injected checks run in temporary Git repositories. |
| `.github/workflows/static-checks.yml` | The single runner step of `.github/workflows/repository-integrity.yml`, with the report directory kept as an artifact. |
| `.github/workflows/pr-milestones.yml` | Pull-request milestone removal on `pull_request_target`, with this repository's workflow conventions, a job summary of each removal and a warning instead of a failure when a pull-request event gets a read-only token. |
| `check_binaries.py` | The binary detection of `tools/check_binaries.py` (`text` unset in `.gitattributes`, or a NUL byte) and its allowlist schema. Here it reads the index rather than the working tree, admits only signature-checked images directly in `assets/`, prints the digest to record, and fails on a NUL-containing file that `.gitattributes` treats as text even when allowlisted. |
| `tests/test_check_binaries.py` | The temporary-repository fixtures of the template's tests, extended to the digest-pinned demo workbook, the image signature, the stale entry and the unstaged allowlist. |
| `.github/binary-allowlist.json` | The template's schema (`schema_version`, and a `sha256` and `reason` per path), one entry since v1.0.1, the macro-free Explorer template; the earlier demonstration workbook was removed before v1.0.0. |
| `format_vba.py` | `tools/format_vba.py`: the same five layout rules, kept because they match this repository's dominant layout; tracked modules in place of the template's source directories, a committed baseline with a two-way ratchet for modules bound to Excel evidence, `--no-baseline`, statement keywords excluded from labels, and continued comments left in place. |
| `tests/test_format_vba.py` | `tests/test_format_vba.py`: its rule, literal and header cases, extended with token-stream, idempotence and drift-undo checks on every tracked module's text and the baseline ratchet in temporary Git repositories. |
| `check_links.py` | `tools/check_links.py`: offline relative-link and GitHub-slug anchor check, and the `--external` request with warnings for 403, 429 and 5xx. This repository is public, so its own wiki pages (as raw Markdown) and issues are requested; only the pages in `UNCHECKED` are skipped. The parser, container and comment handling, and the reviewed exclusions file are this repository's own. |
| `tests/test_check_links.py` | `tests/test_check_links.py`, with fixtures for percent-encoded paths, HTML attributes, duplicate and punctuated headings, wiki-page requests and `UNCHECKED`. |
| `.github/workflows/link-check.yml` | `.github/workflows/link-check.yml`: the weekly and manual external-link run, with this repository's action pins and Python version. |
| `tests/test_pr_milestones_workflow.py` | Offline tests of that workflow: a dependency-free structure check with negative fixtures in place of the template's YAML-parser invariants, and the template's script tests extended to the job summary and the read-only-token path. |
| `tools/setup_repository.py` | The template's settings script: preview/apply/check modes, ruleset comparison and read-back; reworked for this repository's baseline (merge methods, features, two required checks), a `--verify` mode and a JSON evidence record |
| `tests/test_setup_repository.py` | The template's fake-API tests, rebuilt on API responses recorded from this repository |
| `docs/repo_governance/repository-settings.json` | The template's settings configuration format, filled with this repository's live settings |
| `docs/repo_governance/DISTRIBUTION.md` | The template's distribution review, adapted to a public repository and given a pinned Gitleaks history scan |
| `vba_lexer.py` | The shared lexer of `tools/vba_lexer.py`, without the facade-prefix and house-style lookups. |
| `check_vba_source.py` | `tools/check_vba_source.py`: this repository's flat `src/modules/`, `src/workbook/` and `tests/` and nested `benchmark/` homes and `M_STATS_PROBDIST_` names in place of role homes and prefixes; `Option Private Module` required in a named set of modules and forbidden beside `K_STATS_` worksheet functions; no form or workbook rules. |
| `check_vba_conditionals.py` | `tools/check_vba_conditionals.py`, extended to module `#Const` symbols and to the `Win16` and `Mac` constants, with one directive walk shared by the reachable-source model and the `PtrSafe` rule. |
| `check_vba_visibility.py` | The visibility and collision parts of `tools/check_vba_public_api.py`, without its inventory, signature and public-variable rules; multi-identifier `Const` and variable statements are read name by name, and collisions are evaluated per collision group. |
| `tests/test_check_vba.py` | The fixture repositories and the source, conditional, public-API and lexer cases of `tests/test_check_vba.py`, rewritten for this repository's modules and rules. |
| `requirements-lint-ci.txt`, `mypy.ini` | mypy 2.4.1 and its dependency closure from `tools/requirements-quality-ci.txt`, with the hash of every published file, and the strict settings of `pyproject.toml` `[tool.mypy]`, scoped to `tools/` and `.github/scripts/`. |
| `probe_actionlint.py`, `tests/test_quality_gates.py` | The actionlint unknown-key and mypy strict-mode probes of `tests/test_quality_gates.py`; the actionlint probe is a runner check that reuses the actionlint check's own command, with stand-in commands as offline fixtures. |
| `.github/workflows/static-checks.yml` (minimum-python job) | The `minimum-python` job of `.github/workflows/repository-integrity.yml`, running this repository's runner without installed tools. |
| `devbuild/vba_project.py` | `tools/devbuild/vba_project.py`: the [MS-OVBA] compression, the `dir`, `PROJECT` and `PROJECTwm` streams and the [MS-CFB] writer. Class modules are dropped; the decompressor and compound-file reader move in from the template's tests so the verifier can read a built project; names longer than 31 characters and duplicate modules are refused. |
| `devbuild/build_workbook.py` | `tools/devbuild/build_workbook.py`: the module list comes from `regression_sources` instead of the template's workbook configuration, with failure on a missing or unlisted module; one `Build` sheet carries the stamp; the package is stored with a fixed host field so it does not depend on the zlib build or the platform; it writes a SHA-256 manifest of the modules and the workbook. |
| `devbuild/verify_workbook.py` | The `VERIFIED`/`FAIL`/`UNVERIFIED` binding and the stamp reader of `tools/check_excel_run.py`, and the manifest idea of `tools/devbuild/export_manifest.py`, applied to a built workbook and checked against the commit's policy and Git blobs. |
| `tests/test_build_workbook.py` | `tests/test_devbuild.py`: specification compression examples, compound-file and project-stream parse-back, determinism and builds in temporary Git repositories, extended with raw header and FAT checks, `dir` records, and positive and negative manifest bindings. |
| `traffic_alert.py` | The alert part of `tools/traffic_history.py`: the views, stars, forks and new-referrer reasons without clones, and the triage-ready body with a target end date before the milestone's due date. It reads this repository's `traffic-history` CSV columns, and the snapshot collection stays in `daily-traffic.yml`. |
| `tests/test_traffic_alert.py` | The alert cases of `tests/test_traffic_history.py`, rewritten for this repository's CSV files, plus a check that the generated issue passes `check_issues.py`. |
| `.github/workflows/daily-traffic.yml` (alert job) | The `alert` job of `.github/workflows/traffic-history.yml`: no environment, milestone lookup and duplicate check, `gh issue create` with assignee, labels and milestone. |

### Adapted from the repository template at `6927f23`

Label management, adapted from template revision
`6927f233b8bd23479dc7f0cfb045e59139814b40` (#201, #202, #203). Both repositories
are licensed under the Mozilla Public License 2.0.

| File | Adaptation |
| --- | --- |
| `.github/scripts/labels-sync.mjs` | The template's safe pruning and summary escaping, applied to this repository's script. Before any change, every label pruning would delete is checked against all issues and pull requests, open and closed. A name containing a comma is checked by reading every issue page by page, at most 100 pages, failing on a malformed page. Unlike the template, the check runs only when changes are applied, so `--dry-run` still previews an in-use deletion. `inlineCode` and a `markdownEscape` that removes `\r` render every value. The self-test gains the template's pruning and escaping fixtures. |
| `.github/scripts/labels-drift.mjs` | The same helpers, imported from the synchronization script, for every name, colour, repository and manifest path in the drift report. The self-test gains a backtick name, a pipe name and a hostile live label. |
| `.github/workflows/labels-sync.yml` | `pull-requests: read` on the reconcile job, so the issues API includes pull requests in that check. |
| `docs/repo_governance/ISSUE_LABELS.md` | The structure of the template's guide: the pruning paragraph, the usage tables, closing issues and the catalogue table. It is rewritten for this repository's 28 labels, with an Areas table for its 8 repository-specific labels, and keeps this repository's issue rules, `External condition:` example, milestone automation and self-test commands. |
| `tests/test_issue_labels.py` | The catalogue, usage, label-count and Dependabot checks of the template's `tests/test_repository_consistency.py`. They are extended to the common/repository-specific split, a rule for each area label, the closing-issues section, the assignee of all four issue forms, and flow-style YAML lists. |

### Adapted from the repository template at `627bdb0`

Repository settings, adapted from template revision `627bdb0` on its
`release/1.0.0` branch (#206). Both repositories are licensed under the Mozilla
Public License 2.0. The refusal of a private baseline with public-only features
(#207) and the Actions settings checks (#208) are this repository's own: the
template skips those features with a note, and does not read Actions settings.

| File | Adaptation |
| --- | --- |
| `tools/setup_repository.py` | The template's handling of paused Dependabot security updates. `automated-security-fixes` is always read, and the feature counts as on only when it is enabled and not paused. Pause notes say how to resume the feature, the read-back fails while it stays paused, and turning it off still issues the DELETE. It is applied to this repository's observe, assess and plan steps and its JSON evidence (`"on (paused)"`, a `paused` field), with an unreadable endpoint falling back to `security_and_analysis` and stating that the paused state is unknown. |
| `tests/test_setup_repository.py` | The template's paused-updates cases (paused is drift, enabled and not paused matches, an apply that does not resume fails), on this repository's recorded responses, plus the unreadable-endpoint and turn-off cases. |

### Adapted from the repository template at `9fef90d`

The checks of VBA names and calls (#291), adapted from template revision
`9fef90ddd20b8f8c43b39b964a63ed186079b7a4`, the same template as the sections
above, by the same author. Both repositories are licensed under the
Mozilla Public License 2.0.

| File | Adaptation |
| --- | --- |
| `tools/check_vba_identifiers.py` | `tools/check_vba_identifiers.py`, with its rules unchanged and one correction (a comma inside a date literal no longer splits a declaration), on this repository's `vba_lexer.py` and `check_vba_conditionals.py`, which already provide every function it imports. Added: `Scale` on the keyword list, and `ACCEPTED_KEYWORD_NAMES` for one local of the released source. The form, class and document-module rules are kept; `src/workbook/ThisWorkbook.cls` is the one document module tracked here |
| `tools/check_vba_calls.py` | `tools/check_vba_calls.py`, unchanged. Advisory in the template; blocking here, since the tracked source has no finding |
| `tests/test_check_vba_names.py` | The identifier and call fixtures and cases of `tests/test_check_vba.py`, without the form, class and document-module cases; with cases for `Scale`, for the accepted name and for this repository's own source |
