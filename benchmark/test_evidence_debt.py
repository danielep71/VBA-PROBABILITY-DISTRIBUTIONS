"""Fixtures for the evidence-debt registry (#193): every way past its rules is refused.

Each case edits a small Git repository with one release, v1.0.1, and reads it
through the checker and through the function every gate asks (accepted).
"""
from __future__ import annotations

import contextlib
import copy
import io
import json
import shutil
import subprocess
import tempfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

import _evidence_debt as D
import check_evidence_debt as K
import check_grid_coverage as G
import test_gate_degradation as gate

fails: list[str] = []
FIELDS = "function,arg1,arg2,arg3,arg4,regime,evidence_set,reference"
BITS = {"0.5": "3fe0000000000000", "0.25": "3fd0000000000000"}


def check(condition: bool, message: str) -> None:
    if not condition:
        fails.append(message)


def git(root: Path, *args: str) -> str:
    return subprocess.run(
        ["git", "-C", str(root), "-c", "user.name=fixture", "-c", "user.email=fixture@example.invalid",
         *args], check=True, capture_output=True, text=True).stdout.strip()


def commit(root: Path, message: str) -> str:
    git(root, "add", "-A")
    git(root, "commit", "-q", "--allow-empty", "-m", message)
    return git(root, "rev-parse", "HEAD")


def coverage_row(x: str = "0.5", function: str = "Test_Cumulative") -> dict[str, Any]:
    return {"function": function, "arg1_bits": BITS[x], "arg2_bits": "", "arg3_bits": "",
            "arg4_bits": "", "regime": "gap", "evidence_set": "main grid"}


def reference_row(reference: str = "0.31") -> dict[str, Any]:
    return {"function": "Test_Survival", "arguments": ["0.5"], "reference": reference}


def grid(*rows: str) -> str:
    return "\n".join((FIELDS, *rows)) + "\n"


CLAIMED = "Test_Cumulative,0.5,,,,all,main grid,0.69"
GAP = "Test_Cumulative,0.5,,,,gap,main grid,0.69"
GAP_2 = "Test_Cumulative,0.25,,,,gap,main grid,0.6"


class Repo:
    """v1.0.1 without debt, then one commit whose main grid has a gap."""

    def __init__(self) -> None:
        self.root = Path(tempfile.mkdtemp())
        git(self.root, "init", "-q", "-b", "main")
        bench = self.root / "benchmark"
        for folder in (bench, self.root / "docs", self.root / "src" / "modules"):
            folder.mkdir(parents=True)
        (self.root / "src" / "modules" / "A.bas").write_text("x\n")
        (self.root / "docs" / "PUBLIC_API.txt").write_text(
            "# header\nsrc/modules/A.bas\tFunction\tK_STATS_Test_Cumulative\tx\n"
            "src/modules/A.bas\tFunction\tK_STATS_Test_Survival\tx\n")
        (bench / "accuracy_contracts.csv").write_text(
            "contract_id,function,regime,status\nC,Test_Cumulative,all,active\n")
        (bench / "accuracy_row_exemptions.json").write_text(
            json.dumps({"schema_version": G.EXEMPTION_SCHEMA, "exemptions": []}))
        self.version("1.0.1")
        self.grid(CLAIMED)
        self.write([])
        self.first = commit(self.root, "release")
        git(self.root, "tag", "-a", "v1.0.1", "-m", "v1.0.1")
        self.grid(CLAIMED, GAP)
        commit(self.root, "gap")

    def version(self, text: str) -> None:
        (self.root / "VERSION").write_text(text + "\n")

    def grid(self, *rows: str) -> None:
        (self.root / "benchmark" / D.MAIN_GRID).write_text(grid(*rows))

    def write(self, entries: list[Any]) -> None:
        (self.root / D.DEBT_REL).write_text(json.dumps({"schema": D.SCHEMA, "entries": entries}))

    def entry(self, **changes: Any) -> dict[str, Any]:
        digest = "sha256:" + "a" * 64
        base = {"id": "DEBT-1", "kind": "coverage", "owner": "owner", "issue": 7,
                "reason": "waits for a contract", "expiry": "v1.0.2", "grid": D.MAIN_GRID,
                "source": {"commit_sha": self.first, "grid_sha256": digest,
                           "production_modules": {"src/modules/A.bas": digest}},
                "rows": [coverage_row()]}
        return {**base, **changes}

    def run(self, *args: str) -> tuple[int, str]:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = K.main(["--root", str(self.root), *args])
        return code, out.getvalue()

    def coverage_errors(self) -> list[str]:
        """What check_grid_coverage.py and compute_errors.py decide on this tree."""
        bench = self.root / "benchmark"
        result = G.evaluate_paths(bench / D.MAIN_GRID, bench / "accuracy_contracts.csv",
                                  bench / "accuracy_row_exemptions.json")
        return G.validate(result, *D.accepted(self.root, "coverage"))


def case(label: str, needle: str | None, edit: Callable[[Repo], None]) -> None:
    """needle None: the tree passes. Otherwise the checker names it and no gate honours debt."""
    repo = Repo()
    try:
        edit(repo)
        code, output = repo.run()
        errors = repo.coverage_errors()
        if needle is None:
            check(code == 0 and not errors, f"{label}: must pass\n{output}{errors}")
        else:
            check(code == 1 and needle in output, f"{label}: expected {needle!r}\n{output}")
            check(any(needle in error for error in errors) and any("no contract" in error for error in errors),
                  f"{label}: the coverage gate must refuse it too: {errors}")
    finally:
        shutil.rmtree(repo.root, ignore_errors=True)


def register(**changes: Any) -> Callable[[Repo], None]:
    return lambda repo: repo.write([repo.entry(**changes)])


def without(field: str) -> Callable[[Repo], None]:
    def edit(repo: Repo) -> None:
        entry = repo.entry()
        del entry[field]
        repo.write([entry])
    return edit


def history(*versions: list[dict[str, Any]] | None) -> Callable[[Repo], None]:
    """Commit each registry in turn, the last one left in the work tree; None deletes the file."""
    def edit(repo: Repo) -> None:
        for position, changes in enumerate(versions):
            if changes is None:
                (repo.root / D.DEBT_REL).unlink()
            else:
                repo.write([repo.entry(**change) for change in changes])
            if position < len(versions) - 1:
                commit(repo.root, f"registry {position}")
    return edit


# 1. What is allowed: exact, owned, unexpired debt between two releases.
for expiry in ("v1.0.2", "v1.1.0", "v2.0.0"):
    case(f"debt expiring with {expiry}", None, register(expiry=expiry))
case("an expiry brought forward", None, history([{"expiry": "v1.1.0"}], [{"expiry": "v1.0.2"}]))
case("rows moved to another entry with the same expiry", None, history([{}], [{"id": "DEBT-2"}]))


def shrink(repo: Repo) -> None:
    repo.write([repo.entry(rows=[coverage_row(), coverage_row("0.25")])])
    commit(repo.root, "two rows")
    repo.write([repo.entry()])


case("an entry that lost a row", None, shrink)

# 2. Schema: malformed, unknown, duplicate or incomplete entries.
for field in sorted(D.ENTRY_FIELDS):
    case(f"entry without {field}", "must hold exactly", without(field))
for label, needle, changes in (
    ("blank owner", "owner is blank", {"owner": " "}),
    ("null owner", "owner is blank", {"owner": None}),
    ("issue as text", "owning issue", {"issue": "7"}),
    ("issue as a boolean", "owning issue", {"issue": True}),
    ("issue zero", "owning issue", {"issue": 0}),
    ("blank reason", "reason is blank", {"reason": ""}),
    ("unknown field", "must hold exactly", {"until": "later"}),
    ("unknown kind", "unknown kind", {"kind": "accuracy"}),
    ("expiry in words", "is not a release", {"expiry": "next release"}),
    ("expiry without v", "is not a release", {"expiry": "1.0.2"}),
    ("expiry with a leading zero", "is not a release", {"expiry": "v1.0.02"}),
    ("pre-release expiry", "is not a release", {"expiry": "v1.0.2-rc.1"}),
    ("no rows", "at least one row", {"rows": []}),
    ("the same row twice", "registered twice", {"rows": [coverage_row(), coverage_row()]}),
    ("argument that is not binary64", "binary64", {"rows": [{**coverage_row(), "arg1_bits": "0.5"}]}),
    ("row with a wildcard field", "a row must hold", {"rows": [{"function": "Test_Cumulative"}]}),
    ("study row", "main grid", {"rows": [{**coverage_row(), "evidence_set": "study"}]}),
    ("coverage debt of another grid", "coverage debt exists only", {"grid": "holdout/holdout_grid.csv"}),
    ("source without modules", "source must hold", {"source": {"commit_sha": "a" * 40}}),
):
    case(label, needle, register(**changes))
case("duplicate id", "duplicate id", lambda repo: repo.write(
    [repo.entry(), repo.entry(rows=[coverage_row("0.25")])]))
case("one row in two entries", "registered twice",
     lambda repo: repo.write([repo.entry(), repo.entry(id="DEBT-2")]))
for label, needle, text in (
    ("not JSON", "evidence_debt.json", "{"),
    ("unknown schema", "expected schema", '{"schema": "evidence-debt/v2", "entries": []}'),
    ("repeated JSON field", "given twice", '{"schema": "evidence-debt/v1", "entries": [], "entries": []}'),
):
    case(label, needle, lambda repo, text=text: (repo.root / D.DEBT_REL).write_text(text) and None)
case("missing registry", "cannot be read", lambda repo: (repo.root / D.DEBT_REL).unlink())

# 3. Expiry against the release context.
case("expiry with the last release", "expired with v1.0.1", register(expiry="v1.0.1"))
case("expiry before the last release", "expired with v1.0.0", register(expiry="v1.0.0"))
case("expiry that skips a release", "cannot follow", register(expiry="v1.0.3"))
case("expiry far away", "cannot follow", register(expiry="v99.0.0"))


def prepare(version: str, **changes: Any) -> Callable[[Repo], None]:
    def edit(repo: Repo) -> None:
        repo.write([repo.entry(**changes)])
        repo.version(version)
    return edit


case("the release it expires with is prepared", "expired with v1.0.2", prepare("1.0.2"))
case("a later release is prepared", "expired with v1.0.2", prepare("1.1.0"))
case("an earlier release is prepared", "no release ships evidence debt",
     prepare("1.0.2", expiry="v1.1.0"))


def released(repo: Repo) -> None:
    repo.write([repo.entry()])
    commit(repo.root, "debt")
    git(repo.root, "tag", "v1.0.2")
    repo.version("1.0.2")


case("the release was tagged with the debt", "expired with v1.0.2", released)


def shipped(repo: Repo, *after: dict[str, Any]) -> None:
    repo.version("1.0.2")
    repo.write([repo.entry(expiry="v1.1.0")])
    commit(repo.root, "release with debt")
    git(repo.root, "tag", "v1.0.2")
    if after:
        commit(repo.root, "development")
        repo.write([repo.entry(**change) for change in after])


def registered_after_release(repo: Repo) -> None:
    repo.version("1.0.2")
    commit(repo.root, "release without debt")
    git(repo.root, "tag", "v1.0.2")
    repo.write([repo.entry(expiry="v1.1.0")])


case("tagged with debt that expires later", "shipped with v1.0.2", shipped)
case("debt that shipped, in the next development", "shipped with v1.0.2",
     lambda repo: shipped(repo, {"expiry": "v1.1.0"}))
case("debt that shipped, under another name", "shipped with v1.0.2",
     lambda repo: shipped(repo, {"id": "DEBT-2", "expiry": "v1.0.3"}))
case("debt registered after the release", None, registered_after_release)

# 4. The history: an expiry never moves later and an entry never grows.
LATER = {"expiry": "v1.1.0"}
case("edited expiry", "extends the expiry", history([{}], [LATER]))
case("renamed entry", "extends the expiry", history([{}], [{**LATER, "id": "DEBT-2"}]))
case("retired, then added again", "extends the expiry", history([{}], [], [LATER]))
case("file deleted, then restored", "extends the expiry", history([{}], None, [LATER]))
case("expiry brought forward, then moved back", "extends the expiry",
     history([LATER], [{}], [LATER]))
case("extension already committed", "extends the expiry", history([{}], [LATER], [LATER]))
case("entry that gained a row", "gained 1 row(s)", lambda repo: (
    repo.grid(CLAIMED, GAP, GAP_2),
    history([{}], [{"rows": [coverage_row(), coverage_row("0.25")]}])(repo))[1])
case("row taken out of an entry and put back", "gained 1 row(s)", history(
    [{"rows": [coverage_row(), coverage_row("0.25")]}], [{}],
    [{"rows": [coverage_row(), coverage_row("0.25")]}]))
case("reference debt renewed with another reference text and spelling", "extends the expiry",
     history([{"kind": "survival_reference", "rows": [reference_row()]}],
             [{**LATER, "id": "DEBT-2", "kind": "survival_reference",
               "rows": [{**reference_row("0.310"), "arguments": ["0.50"]}]}]))


def discarded_branch(repo: Repo) -> None:
    git(repo.root, "checkout", "-q", "-b", "side")
    repo.write([repo.entry()])
    commit(repo.root, "debt on a branch")
    git(repo.root, "checkout", "-q", "main")
    commit(repo.root, "meanwhile")
    git(repo.root, "merge", "-q", "--no-ff", "-s", "ours", "-m", "merge", "side")
    repo.write([repo.entry(**LATER)])


case("expiry given on a branch whose merge dropped it", "extends the expiry", discarded_branch)


def malformed_history(repo: Repo) -> None:
    (repo.root / D.DEBT_REL).write_text("{")
    commit(repo.root, "broken registry")
    repo.write([repo.entry()])


case("a committed version that cannot be read", "evidence_debt.json at", malformed_history)

# 5. The registries before #193 stay settled.
OLD_COVERAGE, OLD_REFERENCE = D.RETIRED
for label, rel, old, changes in (
    ("coverage row of #22", OLD_COVERAGE, {"rows": [coverage_row()]}, {}),
    ("survival reference of #159", OLD_REFERENCE,
     {"entries": [{"grid": D.MAIN_GRID, **reference_row(), "blocker": "b"}]},
     {"kind": "survival_reference", "rows": [reference_row("0.32")]}),
):
    def retired(repo: Repo, rel: str = rel, old: Any = old, changes: Any = changes) -> None:
        (repo.root / rel).write_text(json.dumps(old))
        commit(repo.root, "old registry")
        (repo.root / rel).unlink()
        commit(repo.root, "old registry settled")
        repo.write([repo.entry(**changes)])
    case(label, "already registered to v1.0.0", retired)

# 6. Scope: released functions and a source in the history.
case("function no release holds", "a new function cannot have evidence debt",
     register(rows=[coverage_row(function="New_Cumulative")]))


def new_function_in_api(repo: Repo) -> None:
    with (repo.root / "docs" / "PUBLIC_API.txt").open("a") as handle:
        handle.write("src/modules/A.bas\tFunction\tK_STATS_New_Cumulative\tx\n")
    commit(repo.root, "new function")
    repo.write([repo.entry(rows=[coverage_row(function="New_Cumulative")])])


case("function added since the release", "a new function cannot have evidence debt", new_function_in_api)
case("source commit outside the history", "source commit",
     lambda repo: repo.write([repo.entry(source={**repo.entry()["source"], "commit_sha": "b" * 40})]))

# 7. Release context: missing or contradictory is a failure, also with an empty registry.
CONTEXT: tuple[tuple[str, str, Callable[[Repo], Any]], ...] = (
    ("no release tag", "no release tag", lambda repo: git(repo.root, "tag", "-d", "v1.0.1")),
    ("VERSION below the tag", "below the last release tag", lambda repo: repo.version("1.0.0")),
    ("VERSION that is not a version", "is not MAJOR.MINOR.PATCH", lambda repo: repo.version("1.0")),
    ("missing VERSION", "VERSION cannot be read", lambda repo: (repo.root / "VERSION").unlink()),
    ("not a Git tree", "release context", lambda repo: shutil.rmtree(repo.root / ".git")),
)
for label, needle, change in CONTEXT:
    def broken(repo: Repo, change: Callable[[Repo], Any] = change) -> None:
        repo.write([repo.entry()])
        change(repo)
    case(label, needle, broken)
    empty = Repo()
    try:
        change(empty)
        code, output = empty.run()
        check(code == 1 and needle in output, f"{label}, empty registry: {output}")
        check(D.accepted(empty.root, "coverage") == ([], []),
              f"{label}: a gate without registered debt needs no release context")
    finally:
        shutil.rmtree(empty.root, ignore_errors=True)


def unmerged_and_prerelease_tags(repo: Repo) -> None:
    git(repo.root, "tag", "v1.0.2-rc.1")
    git(repo.root, "checkout", "-q", "-b", "other")
    commit(repo.root, "elsewhere")
    git(repo.root, "tag", "v3.0.0")
    git(repo.root, "checkout", "-q", "main")
    repo.write([repo.entry()])


case("tags of another branch and of a pre-release", None, unmerged_and_prerelease_tags)

source, shallow = Repo(), Path(tempfile.mkdtemp())
try:
    source.write([source.entry()])
    commit(source.root, "debt")
    subprocess.run(["git", "clone", "-q", "--depth=1", source.root.as_uri(), str(shallow / "c")],
                   check=True, capture_output=True)
    git(shallow / "c", "tag", "v1.0.1")
    problems = D.accepted(shallow / "c", "coverage")[1]
    check(len(problems) == 1 and "shallow" in problems[0], f"a shallow clone is refused: {problems}")
finally:
    shutil.rmtree(source.root, ignore_errors=True)
    shutil.rmtree(shallow, ignore_errors=True)

# 8. The gates: a gap without debt, debt without a gap, one kind never covers the other.
repo = Repo()
try:
    check(any("no contract" in e for e in repo.coverage_errors()), "an unregistered gap fails")
    repo.write([repo.entry(kind="survival_reference", rows=[reference_row()])])
    check(any("no contract" in e for e in repo.coverage_errors()),
          "survival-reference debt does not cover a coverage gap")
    check(len(D.accepted(repo.root, "survival_reference")[0]) == 1, "the survival audit receives its kind")
    repo.write([repo.entry()])
    repo.grid(CLAIMED)
    check(any("no longer a gap" in e for e in repo.coverage_errors()), "a settled row must leave the registry")
    # --draft prints an entry that passes, and writes nothing
    repo.write([])
    repo.grid(CLAIMED, GAP, GAP_2)
    before = git(repo.root, "status", "--porcelain")
    arguments = ["--draft", "DEBT-9", "--owner", "owner", "--issue", "9", "--reason", "why"]
    code, output = repo.run(*arguments, "--expiry", "v1.0.2")
    check(code == 0 and git(repo.root, "status", "--porcelain") == before, "--draft writes nothing")
    drafted = json.loads(output)
    check(len(drafted["rows"]) == 2, "--draft lists every open gap")
    repo.write([drafted])
    check(repo.run()[0] == 0 and repo.coverage_errors() == [], "a drafted entry is accepted")
    check("every main-grid row" in repo.run(*arguments, "--expiry", "v1.0.2")[1],
          "--draft has nothing left to register")
    repo.write([])
    check("expired with v1.0.1" in repo.run(*arguments, "--expiry", "v1.0.1")[1],
          "--draft refuses an entry the rules refuse")
    # the re-base tool rewrites the registry through dump(), which refuses a bad one
    D.dump(repo.root, [repo.entry()])
    check(len(D.load(repo.root)) == 1, "dump and load round-trip")
    bad = copy.deepcopy(repo.entry())
    bad["owner"] = ""
    with contextlib.suppress(D.DebtError):
        D.dump(repo.root, [bad])
        fails.append("dump wrote an invalid entry")
finally:
    shutil.rmtree(repo.root, ignore_errors=True)

# 9. compute_errors.py, the evaluator of the required gate, stops on refused debt.
honoured = D.accepted
D.accepted = lambda root, kind: ([], ["debt DEBT-1 (#7) expired with v1.0.1"])
try:
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        result = gate.run(gate.load_ce())
    check("MAIN-GRID COVERAGE" in out.getvalue() and "expired with v1.0.1" in out.getvalue(),
          "the strict accuracy gate names the refused debt")
    check((result[0] if isinstance(result, tuple) else result) == 1, f"the strict accuracy gate exits 1: {result!r:.80}")
finally:
    D.accepted = honoured

if fails:
    print("FAIL: evidence-debt fixtures")
    for failure in fails:
        print("  - " + failure)
    raise SystemExit(1)
print("PASS: evidence-debt registry (schema, duplicates, expiry against the release context, extension by "
      "edit, rename, retirement and merge, growth, retired registries, new functions, release context, "
      "--draft, and refusal by the coverage gate and the strict accuracy gate)")
