"""Registry of evidence debt and the rules it is read under (#193).

Evidence debt is a committed row that a gate would refuse and that is allowed to
stay for a while: a main-grid row without a contract or exemption (kind
`coverage`), or a survival reference below the 25-digit floor (kind
`survival_reference`). benchmark/evidence_debt.json registers it, and nothing
else does. An entry names an owner, an issue, a reason, the release it expires
with, the source it was found at, and the exact rows it covers.

A pull request can edit the registry, so the registry is never read alone:

  * the release context comes from Git and VERSION, never from the registry or a
    branch name: the last release is the highest vMAJOR.MINOR.PATCH tag that is an
    ancestor of HEAD, and a release is being prepared while VERSION is above it.
    A missing tag, a shallow clone or a VERSION below the tag is a failure;
  * an entry expires with a release that can directly follow the last one, and
    no release ships evidence debt: while one is prepared every entry fails, and
    a row the last release was tagged with keeps failing until it is settled;
  * the history of the registry up to HEAD is read. A row keeps the earliest
    expiry it was ever given, under any entry, and an entry can only lose rows;
  * a function the last release does not hold cannot have debt.

The two registries before #193 are part of that history, with the release that
settled them, so their rows cannot be registered again.
"""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from _api_promotion import MANIFEST_REL, RELEASE_TAG, PromotionError, _git, rows_by_name
from _binary64 import double_key

DEBT_REL = "benchmark/evidence_debt.json"
SCHEMA = "evidence-debt/v1"
MAIN_GRID = "probability_accuracy_grid.csv"
KINDS = ("coverage", "survival_reference")
ENTRY_FIELDS = {"id", "kind", "owner", "issue", "reason", "expiry", "grid", "source", "rows"}
SOURCE_FIELDS = {"commit_sha", "production_modules", "grid_sha256"}
COVERAGE_ROW = ("function", "arg1_bits", "arg2_bits", "arg3_bits", "arg4_bits",
                "regime", "evidence_set")
REFERENCE_ROW = ("function", "arguments", "reference")

# The registries #193 replaced, and the release that shipped with them settled.
RETIRED = {"benchmark/coverage_debt_v1_0_0.json": "v1.0.0",
           "benchmark/survival_reference_debt.json": "v1.0.0"}

Entry = dict[str, Any]
Version = tuple[int, ...]


class DebtError(ValueError):
    """The registry, its history or the release context cannot be read."""


def version_of(text: str) -> Version | None:
    match = RELEASE_TAG.fullmatch(text)
    if not match or any(len(part) > 1 and part[0] == "0" for part in match.groups()):
        return None
    return tuple(int(part) for part in match.groups())


def _name(version: Version) -> str:
    return "v" + ".".join(str(part) for part in version)


def _unique(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for key, value in pairs:
        if key in out:
            raise DebtError(f"field {key!r} is given twice")
        out[key] = value
    return out


def _text(value: Any) -> bool:
    return isinstance(value, str) and bool(value) and value == value.strip()


def _row_problem(kind: str, row: Any) -> str | None:
    fields = COVERAGE_ROW if kind == "coverage" else REFERENCE_ROW
    if not isinstance(row, dict) or set(row) != set(fields):
        return f"a row must hold exactly {', '.join(fields)}"
    if not _text(row["function"]):
        return "function is blank"
    if kind == "coverage":
        if any(not isinstance(row[f], str) or not re.fullmatch(r"([0-9a-f]{16})?", row[f])
               for f in COVERAGE_ROW[1:5]):
            return "an argument is not the 16 hexadecimal digits of a binary64 value"
        if not _text(row["regime"]) or row["evidence_set"] != "main grid":
            return "regime is blank or evidence_set is not 'main grid'"
        return None
    arguments = row["arguments"]
    if (not isinstance(arguments, list) or not 1 <= len(arguments) <= 4
            or not all(_text(a) and not double_key(a).startswith("?") for a in arguments)):
        return "arguments must list one to four finite number tokens"
    return None if _text(row["reference"]) else "reference is blank"


def row_identity(entry: Entry, row: dict[str, Any]) -> tuple[str, ...]:
    """What keeps its expiry: the row, whatever entry or reference text it has."""
    if entry["kind"] == "coverage":
        return ("coverage", *(row[f] for f in COVERAGE_ROW))
    return ("survival_reference", entry["grid"], row["function"],
            *(double_key(a) for a in row["arguments"]))


def _entry_problems(entry: Any) -> list[str]:
    if not isinstance(entry, dict) or set(entry) != ENTRY_FIELDS:
        return [f"must hold exactly {', '.join(sorted(ENTRY_FIELDS))}"]
    problems = [f"{field} is blank" for field in ("id", "owner", "reason", "grid")
                if not _text(entry[field])]
    if type(entry["issue"]) is not int or entry["issue"] < 1:
        problems.append("issue must be the number of the owning issue")
    if not isinstance(entry["expiry"], str) or version_of(entry["expiry"]) is None:
        problems.append(f"expiry {entry['expiry']!r} is not a release vMAJOR.MINOR.PATCH")
    source = entry["source"]
    digest = re.compile(r"sha256:[0-9a-f]{64}")
    if not isinstance(source, dict) or set(source) != SOURCE_FIELDS:
        problems.append(f"source must hold exactly {', '.join(sorted(SOURCE_FIELDS))}")
    else:
        modules = source["production_modules"]
        if not re.fullmatch(r"[0-9a-f]{40}", str(source["commit_sha"])):
            problems.append("source commit_sha must be a full lowercase SHA")
        if not digest.fullmatch(str(source["grid_sha256"])):
            problems.append("source grid_sha256 is not a sha256 digest")
        if (not isinstance(modules, dict) or not modules
                or not all(digest.fullmatch(str(value)) for value in modules.values())):
            problems.append("source production_modules must map each module to a sha256 digest")
    kind = entry["kind"]
    if kind not in KINDS:
        return [*problems, f"unknown kind {kind!r}"]
    if kind == "coverage" and entry["grid"] != MAIN_GRID:
        problems.append(f"coverage debt exists only in {MAIN_GRID}")
    if not isinstance(entry["rows"], list) or not entry["rows"]:
        return [*problems, "rows must list at least one row"]
    for position, row in enumerate(entry["rows"], 1):
        problem = _row_problem(kind, row)
        if problem:
            problems.append(f"row {position}: {problem}")
    return problems


def parse(text: str, label: str = DEBT_REL) -> list[Entry]:
    """The entries of a registry; any malformed or duplicate part is refused."""
    try:
        data = json.loads(text, object_pairs_hook=_unique)
    except ValueError as exc:
        raise DebtError(f"{label}: {exc}") from exc
    if (not isinstance(data, dict) or set(data) != {"schema", "entries"}
            or data["schema"] != SCHEMA or not isinstance(data["entries"], list)):
        raise DebtError(f"{label}: expected schema {SCHEMA} and an entries list")
    problems: list[str] = []
    ids: set[str] = set()
    rows: set[tuple[str, ...]] = set()
    for position, entry in enumerate(data["entries"], 1):
        found = _entry_problems(entry)
        if found:
            name = entry.get("id") if isinstance(entry, dict) else None
            problems += [f"entry {name or position}: {problem}" for problem in found]
            continue
        if entry["id"] in ids:
            problems.append(f"entry {entry['id']}: duplicate id")
        ids.add(entry["id"])
        for row in entry["rows"]:
            identity = row_identity(entry, row)
            if identity in rows:
                problems.append(f"entry {entry['id']}: {row['function']} row registered twice")
            rows.add(identity)
    if problems:
        raise DebtError(f"{label}: " + "; ".join(problems))
    return data["entries"]


def load(root: Path) -> list[Entry]:
    try:
        return parse((root / DEBT_REL).read_text(encoding="utf-8"))
    except OSError as exc:
        raise DebtError(f"{DEBT_REL} cannot be read: {exc.strerror}") from exc


def dump(root: Path, entries: list[Entry]) -> None:
    text = json.dumps({"schema": SCHEMA, "entries": entries}, indent=2, ensure_ascii=False)
    parse(text)
    with open(root / DEBT_REL, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(text + "\n")


class ReleaseContext:
    """The last release in HEAD's history, and the one being prepared, if any."""

    def __init__(self, root: Path) -> None:
        try:
            if _git(root, "rev-parse", "--is-shallow-repository").strip() != "false":
                raise DebtError("the clone is shallow, so the history of the registry is "
                                "incomplete; run git fetch --unshallow --tags")
            merged = _git(root, "tag", "--merged", "HEAD").split()
        except PromotionError as exc:
            raise DebtError(f"release context: {exc}") from exc
        releases = [version for version in map(version_of, merged) if version]
        if not releases:
            raise DebtError("release context: no release tag in the history of HEAD; "
                            "run git fetch --tags")
        self.last = max(releases)
        try:
            text = (root / "VERSION").read_text(encoding="utf-8").strip()
        except OSError as exc:
            raise DebtError(f"release context: VERSION cannot be read: {exc.strerror}") from exc
        version = version_of("v" + text)
        if version is None:
            raise DebtError(f"release context: VERSION {text!r} is not MAJOR.MINOR.PATCH")
        if version < self.last:
            raise DebtError(f"release context: VERSION {text} is below the last release tag "
                            f"{_name(self.last)}")
        self.preparing = version if version > self.last else None

    @property
    def successors(self) -> tuple[Version, ...]:
        major, minor, patch = self.last
        return (major, minor, patch + 1), (major, minor + 1, 0), (major + 1, 0, 0)

    def __str__(self) -> str:
        return (f"last release {_name(self.last)}, "
                + (f"preparing {_name(self.preparing)}" if self.preparing else "in development"))


def _retired_rows(text: str, rel: str) -> set[tuple[str, ...]]:
    data = json.loads(text)
    if "coverage" in rel:
        return {("coverage", *(str(row[f]) for f in COVERAGE_ROW)) for row in data["rows"]}
    return {("survival_reference", e["grid"], e["function"],
             *(double_key(a) for a in e["arguments"])) for e in data["entries"]}


class History:
    """What every version of the registry up to HEAD allowed."""

    def __init__(self, root: Path) -> None:
        self.expiry: dict[tuple[str, ...], Version] = {}
        self.scope: dict[str, set[tuple[str, ...]]] = {}
        for rel in (DEBT_REL, *RETIRED):
            for commit, text in self._versions(root, rel):
                if rel in RETIRED:
                    try:
                        rows = _retired_rows(text, rel)
                    except (KeyError, TypeError, ValueError) as exc:
                        raise DebtError(f"{rel} at {commit[:12]}: {exc}") from exc
                    for row in rows:
                        self._limit(row, RETIRED[rel])
                    continue
                for entry in parse(text, f"{DEBT_REL} at {commit[:12]}"):
                    rows = {row_identity(entry, row) for row in entry["rows"]}
                    self.scope[entry["id"]] = self.scope.get(entry["id"], rows) & rows
                    for row in rows:
                        self._limit(row, entry["expiry"])

    def _limit(self, row: tuple[str, ...], expiry: str) -> None:
        version = version_of(expiry)
        assert version is not None
        self.expiry[row] = min(self.expiry.get(row, version), version)

    @staticmethod
    def _versions(root: Path, rel: str) -> list[tuple[str, str]]:
        try:
            # --full-history: a version on a branch that a merge discarded counts.
            commits = _git(root, "log", "--full-history", "--format=%H", "HEAD", "--", rel).split()
            return [(commit, _git(root, "show", f"{commit}:{rel}")) for commit in commits
                    if _git(root, "ls-tree", "--name-only", commit, "--", rel).strip()]
        except PromotionError as exc:
            raise DebtError(f"history of {rel}: {exc}") from exc


def _released_functions(root: Path, tag: str) -> set[str]:
    """Names the release holds: its public API, and what its main grid measures."""
    try:
        names = {name.removeprefix("k_stats_") for name in rows_by_name(
            _git(root, "show", f"{tag}:{MANIFEST_REL}"), f"{MANIFEST_REL} of {tag}")}
        grid = _git(root, "show", f"{tag}:benchmark/{MAIN_GRID}")
    except PromotionError as exc:
        raise DebtError(f"release {tag}: {exc}") from exc
    return names | {line.split(",", 1)[0].casefold() for line in grid.splitlines()[1:]}


def _shipped_rows(root: Path, tag: str) -> set[tuple[str, ...]]:
    """The debt the release was tagged with, although none should have been."""
    try:
        if not _git(root, "ls-tree", "--name-only", tag, "--", DEBT_REL).strip():
            return set()
        text = _git(root, "show", f"{tag}:{DEBT_REL}")
    except PromotionError as exc:
        raise DebtError(f"release {tag}: {exc}") from exc
    return {row_identity(entry, row) for entry in parse(text, f"{DEBT_REL} of {tag}")
            for row in entry["rows"]}


def findings(root: Path, entries: list[Entry], context: ReleaseContext) -> list[str]:
    """Every rule the entries break; needs the full history and the tags."""
    history = History(root)
    if not entries:
        return []
    found = []
    released = _released_functions(root, _name(context.last))
    shipped = _shipped_rows(root, _name(context.last))
    for entry in entries:
        name, expiry = f"debt {entry['id']} (#{entry['issue']})", version_of(entry["expiry"])
        assert expiry is not None
        rows = {row_identity(entry, row) for row in entry["rows"]}
        if expiry <= (context.preparing or context.last):
            found.append(f"{name} expired with {entry['expiry']}; {context}")
        elif context.preparing:
            found.append(f"{name} would ship with {_name(context.preparing)}; "
                         "no release ships evidence debt")
        elif rows & shipped:
            found.append(f"{name} shipped with {_name(context.last)}; no release ships "
                         "evidence debt, so settle it now")
        elif expiry not in context.successors:
            found.append(f"{name} expires with {entry['expiry']}, which cannot follow "
                         f"{_name(context.last)}; use one of "
                         + ", ".join(map(_name, context.successors)))
        extended = [history.expiry[row] for row in rows if history.expiry.get(row, expiry) < expiry]
        if extended:
            found.append(f"{name} extends the expiry of {len(extended)} row(s) already "
                         f"registered to {_name(min(extended))}")
        grown = rows - history.scope.get(entry["id"], rows)
        if grown:
            found.append(f"{name} gained {len(grown)} row(s); an entry only shrinks, so "
                         "register another gap in an entry of its own")
        new = sorted({row["function"] for row in entry["rows"]
                      if row["function"].casefold() not in released})
        if new:
            found.append(f"{name} covers {', '.join(new)}, not in {_name(context.last)}; "
                         "a new function cannot have evidence debt")
        try:
            _git(root, "merge-base", "--is-ancestor", entry["source"]["commit_sha"], "HEAD")
        except PromotionError:
            found.append(f"{name} source commit {entry['source']['commit_sha'][:12]} is not "
                         "in the history of HEAD")
    return found


def accepted(root: Path, kind: str) -> tuple[list[Entry], list[str]]:
    """The entries of a kind a gate may honour, or why it may honour none.

    An empty registry needs no Git, so the gates still run on a source archive."""
    try:
        entries = load(root)
        problems = findings(root, entries, ReleaseContext(root)) if entries else []
    except DebtError as exc:
        return [], [str(exc)]
    return ([] if problems else [e for e in entries if e["kind"] == kind]), problems
