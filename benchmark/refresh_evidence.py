"""
Regenerate every committed evidence artifact, then run the hosted Accuracy
Gate's checks in the gate's order. Not every gate step is repeated: VERIFY
below lists which are and which are not.

WHY THIS EXISTS
    The regeneration steps have a mandatory order and an easily-forgotten member.
    Two real failures came from running only part of the sequence by hand:

      * accuracy_summary.md generated BEFORE write_manifest.py, so it embedded
        the previous commit SHA and CI's freshness diff failed;
      * numerical_limitations.csv edited without re-rendering benchmark/README.md,
        which is generated from it, so CI's README diff failed.

    Both were caught by CI rather than locally, because a hand-run sequence
    covered some steps and not others. This script runs the whole set, so
    "green here" means "green there".

WHAT IT DOES NOT DO
    It cannot re-export observations - that requires Excel. It warns when the
    source appears to have changed without a fresh export, but the warning is a
    heuristic: only you know whether the export ran. Rebinding the manifest
    without re-exporting is worse than leaving it stale, because it certifies
    old measurements as belonging to new code.

USAGE
    Requires Git on PATH and a checkout with complete history. GitHub Desktop
    users must add its bundled Git to PATH or install Git separately. Git is
    not needed to use the VBA library; it is needed to validate its evidence.

    python refresh_evidence.py            regenerate summaries (writes neither
                                          manifest), then verify
    python refresh_evidence.py --check    verify only, change nothing: the
                                          verify outputs go to a temporary
                                          directory, and the run fails if the
                                          working tree changed
    python refresh_evidence.py --bind-exported-main --bind-exported-holdout
                                          only immediately after a real Excel
                                          export of the corresponding grid
    python refresh_evidence.py --bind-exported-holdout
                                          bind a holdout just exported by Excel,
                                          then regenerate and verify
"""
import hashlib
import os
import subprocess
import sys
import tempfile

from excel_certification import CertificationError, git_text
from render_readme_assurance import AssuranceError, excel_facts

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
HOLDOUT = os.path.join(HERE, "holdout")
HOLDOUT_OLDER = os.path.join(HERE, "holdout_older")

# Placeholder in VERIFY argv. main() replaces it with a temporary directory
# that exists only for the verify pass.
SCRATCH = "{scratch}"

# (label, working directory, argv). Order matters: the manifest must be written
# before the summary, because the summary embeds the manifest's commit SHA and
# timestamp.
# Neither manifest is written here. Ordinary regeneration refreshes SUMMARIES;
# binding is an assertion about how the observations were produced, and only a
# fresh Excel export can make it. 9fba175 rebound the main manifest through
# this list on a bare `refresh_evidence.py`, converting a truthful stale
# boundary into a false clean binding. Binding now requires
# --bind-exported-main or --bind-exported-holdout, and each passes
# --from-fresh-export to the writer explicitly.
REGENERATE = [
    ("accuracy summary", HERE, ["compute_errors.py", "--out", "accuracy_summary.md"]),
    ("main-grid coverage summary", HERE, ["check_grid_coverage.py"]),
    ("benchmark README contract table", HERE, ["render_contract_table.py", "--write"]),
    ("independent holdout summary", HOLDOUT, ["analyze_holdout.py"]),
    # Exits non-zero while an older-families contract fails; the summary
    # records the failure and check_holdout_older_summary.py, run by
    # test_evidence_tools.py, fails only when it is stale (#164).
    ("older-families holdout summary", HOLDOUT_OLDER, ["analyze_holdout_older.py"]),
    # Writes floor_results.json and the comparison table of CONTRIBUTING.md
    # (#513); exits non-zero while an inferior point has no disposition.
    ("Excel floor summary", os.path.join(HERE, "excel_function_map"), ["floor_check.py"]),
    # Last: the root README block is rendered from every summary above (#28).
    ("root README assurance block", HERE, ["render_readme_assurance.py", "--write"]),
]

MAIN_BINDING = (
    "bind main observations to source",
    HERE,
    ["write_manifest.py", "--from-fresh-export"],
)

HOLDOUT_BINDING = (
    "bind independent holdout to source",
    HERE,
    ["write_manifest.py", "--holdout", "--from-fresh-export"],
)

# Follows the order of .github/workflows/accuracy-gate.yml, but is not a full
# mirror of it. Gate steps run here: test_evidence_tools.py, the strict
# compute_errors.py run, test_gate_degradation.py, check_source_thresholds.py,
# test_analyze_holdout.py, analyze_holdout.py, check_excel_certification.py
# and render_readme_assurance.py --check. Gate steps NOT run here: the #13
# positive-ratio study-analyzer step, the accuracy_tiers.py currency check
# (#327), and the `git diff --exit-code` checks on
# accuracy_summary.md, README.md (after render_contract_table.py --write) and
# holdout_summary.md; main() lists changed artifacts afterwards but does not
# fail on them. test_manifest.py is an extra entry: the gate runs it only
# inside test_evidence_tools.py. The evaluator tests run first on purpose: a
# broken evaluator makes every verdict below meaningless rather than merely
# wrong.
# No step here writes a committed path. The two steps that write a summary
# get a SCRATCH output, as the hosted gate gives its strict run
# ${RUNNER_TEMP}. Before #88 the strict gate ran with compute_errors.py's
# default --out, so `--check` rewrote the tracked accuracy_summary.md. Only
# REGENERATE writes the committed summaries.
VERIFY = [
    ("evaluator unit tests", HERE, ["test_evidence_tools.py"]),
    ("manifest unit tests", HERE, ["test_manifest.py"]),
    ("strict accuracy gate", HERE, ["compute_errors.py", "--out",
                                    os.path.join(SCRATCH, "accuracy_summary.md")]),
    ("gate blocks without references", HERE, ["test_gate_degradation.py"]),
    ("source claims vs registries", HERE, ["check_source_thresholds.py"]),
    ("holdout analyzer tests", HOLDOUT, ["test_analyze_holdout.py"]),
    ("independent holdout", HOLDOUT, ["analyze_holdout.py", "--out",
                                      os.path.join(SCRATCH, "holdout_summary.md")]),
    # The retained record is live evidence, not a fixture: its candidate,
    # sources and exported-grid digests must match this commit (#47).
    ("retained Excel record", HERE, ["check_excel_certification.py", "--record",
                                     "excel_regression_record.json", "--require-pass",
                                     "--allow-carried"]),
    ("root README assurance block", HERE, ["render_readme_assurance.py", "--check"]),
]

ARTIFACTS = [
    "benchmark/accuracy_summary.md",
    "benchmark/coverage_summary.md",
    "benchmark/README.md",
    "benchmark/observation_manifest.json",
    "benchmark/holdout/holdout_summary.md",
    "benchmark/holdout_older/holdout_older_summary.md",
    "README.md",
]


def run(cwd, argv):
    """Run a benchmark script with the interpreter that started this one."""
    proc = subprocess.run([sys.executable] + argv, cwd=cwd,
                          capture_output=True, text=True)
    return proc.returncode, (proc.stdout + proc.stderr).strip()


def git(*args):
    """
    Run git, or report politely that it is unavailable.

    These status/diff calls provide convenience output only. Evidence validation
    separately requires Git on PATH and local history, checked before any writes
    in main(). GitHub Desktop's bundled Git is usable when added to PATH.
    """
    try:
        proc = subprocess.run(["git"] + list(args), cwd=ROOT,
                              capture_output=True, text=True)
    except (FileNotFoundError, OSError):
        return None, ""
    return proc.returncode, proc.stdout.strip()


def worktree_state():
    """
    Fingerprint the working tree as Git sees it: the status of every tracked
    and untracked (not ignored) path, and the bytes of every tracked change
    against HEAD. --check compares the fingerprint before and after
    verification, so a write to the tree fails the run whichever step made
    it. None when Git cannot report the state.
    """
    digest = hashlib.sha256()
    for args in (["status", "--porcelain=v1", "-z", "--untracked-files=all"],
                 ["diff", "HEAD", "--binary", "--no-ext-diff", "--no-textconv"]):
        try:
            proc = subprocess.run(["git"] + args, cwd=ROOT, capture_output=True)
        except (FileNotFoundError, OSError):
            return None
        if proc.returncode != 0:
            return None
        digest.update(proc.stdout + b"\0")
    return digest.hexdigest()


def warn_if_export_looks_missing():
    """
    Heuristic: a modified .bas alongside an unmodified observation grid usually
    means the Excel export has not been re-run. Warn, never block - the check
    cannot be certain, and a false block would be worse than a false warning.
    """
    code, out = git("status", "--porcelain")
    if code is None or code != 0:
        return
    # "XY path" - split rather than slice a fixed width, which mis-handles
    # staged entries and produced a truncated path in an earlier version.
    changed = {line.split(maxsplit=1)[1].strip()
               for line in out.splitlines() if line.strip() and " " in line}
    src_changed = any(p.endswith(".bas") and p.startswith("src/") for p in changed)
    grid_changed = "benchmark/probability_accuracy_grid.csv" in changed
    if src_changed and not grid_changed:
        print("  ! WARNING: a src/*.bas file is modified but the observation grid")
        print("             is not. If the change affects any computed value, the")
        print("             Excel export must be re-run BEFORE this script, or the")
        print("             manifest will certify old measurements as belonging to")
        print("             new code. Comment-only edits are fine.")
        print()


def main():
    check_only = "--check" in sys.argv
    bind_main = "--bind-exported-main" in sys.argv
    bind_exported_holdout = "--bind-exported-holdout" in sys.argv
    unknown = set(sys.argv[1:]) - {"--check", "--bind-exported-main",
                                   "--bind-exported-holdout"}
    if unknown or (check_only and (bind_main or bind_exported_holdout)):
        raise SystemExit("usage: refresh_evidence.py [--check | "
                         "--bind-exported-main] [--bind-exported-holdout]")
    # Do not regenerate summaries or bind manifests and only then discover
    # that the mandatory Git-backed verification cannot run.
    try:
        # HEAD alone can exist in a depth-1 checkout while historical candidates
        # and the provenance guard's negative-control commits are unavailable.
        if git_text(ROOT, "rev-parse", "--is-shallow-repository").strip() != "false":
            raise CertificationError("complete Git history is required; fetch --unshallow first")
        excel_facts(ROOT)
    except (CertificationError, AssuranceError) as exc:
        print(f"FAIL: evidence refresh prerequisite: {exc}")
        raise SystemExit(1)
    before = worktree_state() if check_only else None

    if not check_only:
        warn_if_export_looks_missing()
        print("Regenerating committed artifacts")
        regenerate = list(REGENERATE)
        if bind_main:
            # Explicit, and only valid immediately after a real export: the
            # summary embeds the manifest's SHA, so binding precedes it.
            regenerate.insert(0, MAIN_BINDING)
        if bind_exported_holdout:
            # The flag is intentionally explicit: a holdout binding asserts a
            # fresh Excel export of the holdout grid and must not be rewritten
            # merely because a developer regenerated summaries.
            regenerate.insert(1 if bind_main else 0, HOLDOUT_BINDING)
        for label, cwd, argv in regenerate:
            code, out = run(cwd, argv)
            # compute_errors exits non-zero on a failing gate; that is reported
            # by the verify pass below, so regeneration continues either way.
            print(f"  {'ok ' if code == 0 else '(!)'} {label}")
        print()

    print("Verifying, in the order the hosted Accuracy Gate runs")
    failures = []
    with tempfile.TemporaryDirectory(prefix="refresh-evidence-") as scratch:
        for label, cwd, argv in VERIFY:
            code, out = run(cwd, [a.replace(SCRATCH, scratch) for a in argv])
            print(f"  {'PASS' if code == 0 else 'FAIL'}  {label}")
            if code != 0:
                failures.append((label, out))

    if check_only:
        # VERIFY writes nothing committed by construction; this confirms it.
        # Nothing is restored: a step that writes to the tree is a defect to
        # fix, not a side effect to hide.
        label = "--check left the working tree unchanged"
        unchanged = before is not None and worktree_state() == before
        print(f"  {'PASS' if unchanged else 'FAIL'}  {label}")
        if not unchanged:
            failures.append((label, "the working tree changed during verification "
                                    "(or Git could not report it); see git status"))

    print()
    code, out = git("status", "--porcelain", *ARTIFACTS)
    if code is None:
        print("Artifacts regenerated. (git is not on PATH, so the changed-file")
        print("list is unavailable - commit whatever GitHub Desktop shows under")
        print("benchmark/.)")
        touched = []
    else:
        touched = [l.split(maxsplit=1)[1].strip()
                   for l in out.splitlines() if l.strip() and " " in l]
    if touched:
        print("Artifacts changed - commit these with the source:")
        for t in touched:
            print(f"  {t}")
        # A manifest whose only change is the recorded commit SHA means the
        # PREVIOUS commit shipped evidence bound to the commit before it. Not a
        # correctness problem - the source hashes still matched - but it is drift
        # worth naming rather than leaving the maintainer to infer.
        code, diff = git("diff", "--", "benchmark/observation_manifest.json")
        diff = diff or ""
        old_sha = new_sha = None
        for line in diff.splitlines():
            if '"commit_sha"' in line and line.startswith("-"):
                old_sha = line.split('"')[3]
            elif '"commit_sha"' in line and line.startswith("+"):
                new_sha = line.split('"')[3]
        if old_sha and new_sha and old_sha != new_sha:
            print()
            print(f"  note: the committed manifest recorded {old_sha}, but HEAD is")
            print(f"        {new_sha}. The last commit shipped evidence bound to the")
            print("        commit before it. Running this script as part of every")
            print("        evidence commit keeps the two in step.")
    elif code is not None:
        print("Artifacts already current - nothing to commit here.")

    if failures:
        print()
        print(f"{len(failures)} check(s) failed. CI will fail too:")
        for label, out in failures:
            first = out.splitlines()[0] if out else "(no output)"
            print(f"  {label}: {first}")
        sys.exit(1)

    print()
    print("All checks pass. CI should agree.")


if __name__ == "__main__":
    main()
