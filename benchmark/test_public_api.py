#!/usr/bin/env python3
"""Negative controls for check_public_api.py."""
from __future__ import annotations

import contextlib
import csv
import io
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import _api_promotion as P
import _manifest
import check_public_api as A

FAILS: list[str] = []
FIXTURE_MODULES = (
    "src/modules/M_STATS_PROBDIST_CORE.bas",
    "src/modules/M_STATS_PROBDIST_SPECIALFUNCS.bas",
    "src/modules/M_STATS_PROBDIST_NORMALFAMILY.bas",
    "src/modules/M_STATS_PROBDIST_TFAMILY.bas",
    "src/modules/M_STATS_PROBDIST_CONTINUOUS.bas",
    "src/modules/M_STATS_PROBDIST_DISCRETE.bas",
)


def check(condition: bool, message: str) -> None:
    if not condition:
        FAILS.append(message)


def expect_fail(root: Path, manifest: Path, label: str) -> None:
    rc = A.main(["--root", str(root), "--manifest", str(manifest)])
    check(rc != 0, label + " must fail")


def expect_pass(root: Path, manifest: Path, label: str) -> None:
    rc = A.main(["--root", str(root), "--manifest", str(manifest)])
    check(rc == 0, label + " must pass")


def git(root: Path, *args: str) -> None:
    subprocess.run(["git", "-C", str(root), "-c", "user.name=fixture",
                    "-c", "user.email=fixture@example.invalid", "-c", "commit.gpgsign=false",
                    "-c", "tag.gpgsign=false", *args], check=True, capture_output=True)


def commit(root: Path, message: str) -> None:
    git(root, "add", "-A")
    git(root, "commit", "-q", "-m", message)


def module_text(decl: str, body: str = "    K_STATS_Test = X\n") -> str:
    return (
        'Attribute VB_Name = "M"\n'
        "Option Explicit\n\n"
        + decl
        + "\n"
        + body
        + "End Function\n"
    )


def make_repo() -> tuple[Path, Path]:
    root = Path(tempfile.mkdtemp())
    git(root, "init", "-q")
    for rel in FIXTURE_MODULES:
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        if rel.endswith("CORE.bas"):
            path.write_text(
                module_text(
                    "Public Function K_STATS_Test( _\n"
                    "    ByVal X As Double, _\n"
                    "    Optional ByRef Status As String = \"\") _\n"
                    "    As Variant"
                ),
                encoding="utf-8",
            )
        else:
            path.write_text('Attribute VB_Name = "Empty"\nOption Explicit\n', encoding="utf-8")
    # The production module list comes from the Git index, so stage the fixtures.
    git(root, "add", "--", "src")
    manifest = root / "docs" / "PUBLIC_API.txt"
    manifest.parent.mkdir(parents=True, exist_ok=True)
    manifest.write_text(A.render(A.collect(root)), encoding="utf-8")
    # The compatibility baseline is the last release tag before HEAD.
    commit(root, "release")
    git(root, "tag", "-a", "v1.0.0", "-m", "v1.0.0")
    (root / P.RECORD_REL).write_text(P.render_record([]), encoding="utf-8")
    commit(root, "after the release")
    return root, manifest


def run(root: Path, *args: str) -> tuple[int, str]:
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        rc = A.main(["--root", str(root), *args])
    return rc, out.getvalue()


def refused(root: Path, label: str, needle: str, *args: str) -> None:
    """The command fails for the stated reason, and a refused --write changes no file."""
    paths = [root / P.MANIFEST_REL, root / P.RECORD_REL]
    before = [path.read_bytes() if path.exists() else None for path in paths]
    rc, out = run(root, *args)
    check(rc == 1 and needle in out, f"{label} must fail with {needle!r}; got {rc}: {out}")
    after = [path.read_bytes() if path.exists() else None for path in paths]
    check(before == after, f"{label} must not write")


def accepted(root: Path, label: str, *args: str) -> None:
    rc, out = run(root, *args)
    check(rc == 0, f"{label} must pass; got: {out}")


ADDED = ("\nPublic Function K_STATS_{0}(ByVal X As Double) As Double\n"
         "    K_STATS_{0} = X\nEnd Function\n")
CONTRACT_FIELDS = ("function", "status")
GRID_FIELDS = ("function", "vba_kernel", "arg1", "arg2", "arg3", "arg4", "observed_vba",
               "evidence_set", "expected_error")


def write_rows(path: Path, fields: tuple[str, ...], rows: list[dict[str, str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fields, restval="", lineterminator="\n")
        writer.writeheader()
        writer.writerows(rows)


def evidence(root: Path, *names: str, status: str = "active", main_observed: str = "1E0;0",
             evidence_set: str = "main grid", held_x: str = "2", held_error: str = "",
             bind: bool = True) -> None:
    """Contracts, grids and bindings that cover `names`; each keyword spoils one part."""
    def row(name: str, x: str, observed: str, **extra: str) -> dict[str, str]:
        return {"function": name, "vba_kernel": "K_STATS_" + name, "arg1": x,
                "observed_vba": observed, **extra}
    write_rows(root / P.CONTRACTS, CONTRACT_FIELDS,
               [{"function": name, "status": status} for name in names])
    write_rows(root / P.GRID, GRID_FIELDS,
               [row(name, "1", main_observed, evidence_set=evidence_set) for name in names])
    write_rows(root / P.HOLDOUT, GRID_FIELDS,
               [row(name, held_x, "2E0", evidence_set="holdout", expected_error=held_error)
                for name in names])
    if bind:
        for build, grid, target in (
                (_manifest.build_manifest, P.GRID, "benchmark/observation_manifest.json"),
                (_manifest.build_holdout_manifest, P.HOLDOUT,
                 "benchmark/holdout/holdout_manifest.json")):
            data = build(str(root), str(root / grid), str(root / P.CONTRACTS), "t0")
            (root / target).write_text(json.dumps(data), encoding="utf-8")


def promotion_fixtures() -> None:
    """The additive-only rules against the last release (#192)."""
    root, manifest = make_repo()
    core = root / FIXTURE_MODULES[0]
    second = root / FIXTURE_MODULES[1]
    record = root / P.RECORD_REL
    released = core.read_text(encoding="utf-8")
    empty = second.read_text(encoding="utf-8")

    def regenerate() -> None:
        """The bypass: a manifest rewritten by hand to match the changed source."""
        manifest.write_text(A.render(A.collect(root)), encoding="utf-8")

    def restore() -> None:
        git(root, "checkout", "-q", "--", ".")

    try:
        accepted(root, "unchanged API with --write", "--write")

        # A manifest regenerated in the same change cannot hide a break, committed or not.
        breaks = {
            "removal": (ADDED.format("Other"), "", "removed since v1.0.0"),
            "signature change": (released.replace("X As Double", "X As Long"), "", "changed since"),
            "default change": (released.replace('= ""', '= "ok"'), "", "changed since"),
            "return type change": (released.replace("As Variant", "As Double"), "", "changed since"),
            "module movement": ("Option Explicit\n", released, "changed since"),
            "change of case": (released.replace("K_STATS_Test(", "K_STATS_TEST("), "",
                               "changed since"),
        }
        for label, (text, other, needle) in breaks.items():
            core.write_text(text, encoding="utf-8")
            second.write_text(other or empty, encoding="utf-8")
            refused(root, label + " with --write", needle, "--write", "--issue", "7")
            regenerate()
            refused(root, label + " with a regenerated manifest", needle)
            git(root, "commit", "-q", "-a", "-m", label)
            refused(root, label + " committed", needle)
            git(root, "reset", "-q", "--hard", "HEAD~1")

        core.write_text(released + ADDED.format("Test"), encoding="utf-8")
        refused(root, "duplicate name", "duplicate public API name", "--write", "--issue", "7")

        # An addition needs its evidence, bound to this source.
        core.write_text(released + ADDED.format("Added"), encoding="utf-8")
        write = ("--write", "--issue", "7")
        refused(root, "addition without evidence files", "is missing", *write)
        evidence(root, "Unrelated")
        refused(root, "addition without a contract", "K_STATS_Added: no active contract", *write)
        refused(root, "addition without a main row", "K_STATS_Added: no observed main-grid", *write)
        refused(root, "addition without a holdout row", "K_STATS_Added: no observed row", *write)
        evidence(root, "Added", status="characterization_only")
        refused(root, "inactive contract", "no active contract", *write)
        evidence(root, "Added", main_observed="")
        refused(root, "main row without an observation", "no observed main-grid", *write)
        evidence(root, "Added", evidence_set="some_study")
        refused(root, "study row in place of a main row", "no observed main-grid", *write)
        evidence(root, "Added", held_x="1.0")
        refused(root, "holdout that repeats the fitting point", "no observed row", *write)
        evidence(root, "Added", held_error="1")
        refused(root, "holdout row that expects an error", "no observed row", *write)
        evidence(root, "Added")
        core.write_text(core.read_text(encoding="utf-8").replace(
            "K_STATS_Added = X", "K_STATS_Added = X + 1#"), encoding="utf-8")
        refused(root, "evidence of another source", "main grid not bound", *write)
        refused(root, "holdout of another source", "holdout not bound", *write)

        # A complete addition passes, and only through --write.
        evidence(root, "Added")
        refused(root, "addition without an owning issue", "--issue N", "--write")
        regenerate()
        refused(root, "addition with a manifest written by hand", "without a promotion record")
        accepted(root, "complete addition with --write", *write)
        accepted(root, "complete addition")
        entry = json.loads(record.read_text(encoding="utf-8"))["promotions"][0]
        check(entry["baseline_tag"] == "v1.0.0" and set(entry["candidate_source"]) ==
              set(FIXTURE_MODULES) and entry["additions"][0]["issue"] == 7
              and "K_STATS_Added" in entry["additions"][0]["declaration"],
              "the record must name the baseline, the candidate source and the addition")
        accepted(root, "a second --write keeps the recorded issue", "--write")
        commit(root, "add a function")
        accepted(root, "committed addition")

        # The record cannot drift from the source it describes.
        text = record.read_text(encoding="utf-8")
        for label, old, new in (("edited issue", '"issue": 7', '"issue": 0'),
                                ("edited source hash", "sha256:", "sha256:0"),
                                ("edited baseline", '"v1.0.0"', '"v0.9.0"')):
            check(old in text, label + ": fixture text missing")
            record.write_text(text.replace(old, new, 1), encoding="utf-8")
            refused(root, label, "promotion")
        record.write_text("{}", encoding="utf-8")
        refused(root, "malformed record", "expected schema")
        record.unlink()
        refused(root, "missing record", "is missing")
        restore()

        # No release holds the addition yet, so it can still change or go.
        core.write_text(released + ADDED.format("Added").replace("ByVal X", "ByRef X"),
                        encoding="utf-8")
        evidence(root, "Added")
        accepted(root, "unreleased addition changed", *write)
        core.write_text(released, encoding="utf-8")
        regenerate()
        refused(root, "record of an addition that is gone", "adds nothing")
        accepted(root, "unreleased addition removed", "--write")
        accepted(root, "API back to the release")
        restore()

        # Release it: the release commit is compared with the release before it.
        git(root, "tag", "-a", "v1.1.0", "-m", "v1.1.0")
        git(root, "tag", "v9.0.0-rc.1")
        rc, out = run(root)
        check(rc == 0 and "1 added since v1.0.0" in out, "release commit: " + out)
        (root / "note.txt").write_text("next cycle\n", encoding="utf-8")
        commit(root, "next cycle")
        rc, out = run(root)
        check(rc == 0 and "0 added since v1.1.0" in out, "after the release: " + out)
        record.write_text(P.render_record([]), encoding="utf-8")
        refused(root, "released promotion removed", "were edited or removed")
        refused(root, "released promotion removed, --write", "were edited or removed", "--write")
        restore()
        core.write_text(released, encoding="utf-8")
        regenerate()
        refused(root, "released addition removed", "removed since v1.1.0")
        restore()

        # Without a release tag there is nothing to trust.
        git(root, "tag", "-d", "v1.0.0", "v1.1.0")
        refused(root, "clone without tags", "git fetch --tags")
        refused(root, "clone without tags, --write", "git fetch --tags", "--write")
    finally:
        shutil.rmtree(root, ignore_errors=True)


root, manifest = make_repo()
try:
    expect_pass(root, manifest, "baseline")

    core = root / FIXTURE_MODULES[0]
    second = root / FIXTURE_MODULES[1]
    baseline = core.read_text(encoding="utf-8")

    # Function-body and formatting changes are not API changes.
    core.write_text(baseline.replace("K_STATS_Test = X", "K_STATS_Test = X + 0#"), encoding="utf-8")
    expect_pass(root, manifest, "implementation-only edit")

    wrapped = baseline.replace(
        "Public Function K_STATS_Test( _\n    ByVal X As Double, _",
        "Public    Function   K_STATS_Test(    _\n       ByVal   X   As   Double,    _",
    )
    core.write_text(wrapped, encoding="utf-8")
    expect_pass(root, manifest, "whitespace/line wrapping edit")

    mutations = {
        "rename": baseline.replace("K_STATS_Test", "K_STATS_Renamed"),
        "parameter type": baseline.replace("X As Double", "X As Long"),
        "ByVal to ByRef": baseline.replace("ByVal X", "ByRef X"),
        "optional removed": baseline.replace("Optional ByRef Status", "ByRef Status"),
        "default changed": baseline.replace('Status As String = ""', 'Status As String = "ok"'),
        "return type": baseline.replace("As Variant\n", "As Double\n", 1),
        "parameter order": baseline.replace(
            "ByVal X As Double, _\n    Optional ByRef Status As String = \"\"",
            "Optional ByRef Status As String = \"\", _\n    ByVal X As Double",
        ),
    }
    for label, text in mutations.items():
        core.write_text(text, encoding="utf-8")
        expect_fail(root, manifest, label)

    # Additive public API is drift until deliberately accepted in the manifest.
    core.write_text(
        baseline + "\nPublic Function K_STATS_Added(ByVal X As Double) As Double\n"
        "    K_STATS_Added = X\nEnd Function\n",
        encoding="utf-8",
    )
    expect_fail(root, manifest, "added K_STATS function")

    # Moving an unchanged function between production modules is API drift too.
    core.write_text('Attribute VB_Name = "M"\nOption Explicit\n', encoding="utf-8")
    second.write_text(baseline, encoding="utf-8")
    expect_fail(root, manifest, "module movement")

    # PROB_* linkage is project-internal and deliberately excluded from the product manifest.
    core.write_text(
        baseline + "\nPublic Function PROB_ProjectHelper(ByVal X As Double) As Double\n"
        "    PROB_ProjectHelper = X\nEnd Function\n",
        encoding="utf-8",
    )
    second.write_text('Attribute VB_Name = "Empty"\nOption Explicit\n', encoding="utf-8")
    expect_pass(root, manifest, "project-scoped Public PROB helper")

    core.write_text(
        baseline + "\nPrivate Function PROB_Internal(ByVal X As Double) As Double\n"
        "    PROB_Internal = X\nEnd Function\n",
        encoding="utf-8",
    )
    expect_pass(root, manifest, "Private PROB helper")

    # Public exporters outside src/ are intentionally not part of the product API.
    exporter = root / "benchmark" / "SomeExporter.bas"
    exporter.parent.mkdir(parents=True, exist_ok=True)
    exporter.write_text(
        'Attribute VB_Name = "SomeExporter"\nPublic Sub Export_Something()\nEnd Sub\n',
        encoding="utf-8",
    )
    expect_pass(root, manifest, "benchmark Public Sub outside production API")

    # The production module list is derived from the tracked src/ files.
    extra_api = (
        'Attribute VB_Name = "Extra"\nOption Explicit\n\n'
        "Public Function K_STATS_Extra(ByVal X As Double) As Double\n"
        "    K_STATS_Extra = X\nEnd Function\n"
    )
    untracked = root / "src" / "modules" / "M_STATS_PROBDIST_EXTRA.bas"
    untracked.write_text(extra_api, encoding="utf-8")
    check(
        "src/modules/M_STATS_PROBDIST_EXTRA.bas" not in A.production_modules(root),
        "present-but-untracked src module must not be picked up",
    )
    expect_pass(root, manifest, "present-but-untracked src module")
    git(root, "add", "--", str(untracked.relative_to(root)))
    check(
        "src/modules/M_STATS_PROBDIST_EXTRA.bas" in A.production_modules(root),
        "newly tracked src module must be picked up",
    )
    expect_fail(root, manifest, "newly tracked src module with K_STATS API")
    git(root, "rm", "-q", "--cached", "--", str(untracked.relative_to(root)))
    untracked.unlink()
    expect_pass(root, manifest, "untracked module removed again")

    nested = root / "src" / "modules" / "sub" / "M_STATS_PROBDIST_NESTED.bas"
    nested.parent.mkdir(parents=True, exist_ok=True)
    nested.write_text(extra_api.replace("Extra", "Nested"), encoding="utf-8")
    git(root, "add", "--", str(nested.relative_to(root)))
    expect_fail(root, manifest, "tracked nested src module with K_STATS API")
    git(root, "rm", "-q", "--cached", "--", str(nested.relative_to(root)))
    shutil.rmtree(nested.parent)

    # A tracked production module that is missing on disk fails closed.
    third = root / FIXTURE_MODULES[2]
    third_text = third.read_text(encoding="utf-8")
    third.unlink()
    expect_fail(root, manifest, "tracked production module missing on disk")
    third.write_text(third_text, encoding="utf-8")
    expect_pass(root, manifest, "tracked production module restored")

    # Without Git the tracked set is unknown: fail closed, never glob.
    no_git = Path(tempfile.mkdtemp())
    try:
        shutil.copytree(root / "src", no_git / "src")
        shutil.copytree(root / "docs", no_git / "docs")
        expect_fail(no_git, no_git / "docs" / "PUBLIC_API.txt", "root that is not a Git work tree")
        nested_root = root / "nested"
        shutil.copytree(no_git, nested_root)
        expect_fail(nested_root, nested_root / "docs" / "PUBLIC_API.txt",
                    "root below the Git top level")
        shutil.rmtree(nested_root)
    finally:
        shutil.rmtree(no_git, ignore_errors=True)
    expect_pass(root, manifest, "baseline after module-list fixtures")
finally:
    shutil.rmtree(root, ignore_errors=True)

promotion_fixtures()

if FAILS:
    print("FAIL: public API checker fixtures")
    for failure in FAILS:
        print("  - " + failure)
    raise SystemExit(1)
print("PASS: public API checker fixtures (name, type, ByVal/ByRef, Optional/default, "
      "parameter order, return type, additive API, module movement, a newly tracked or "
      "missing src module and a non-Git root fail; body/format/PROB-helper/"
      "benchmark-exporter edits and untracked src files pass; since the last release tag only "
      "additions with evidence and a promotion record pass, also with a regenerated manifest)")
