"""Promotion rules of the public API baseline (#192), used by check_public_api.py.

docs/PUBLIC_API.txt can be regenerated in the pull request that changes the
source, so on its own it cannot show that an API change is compatible. These
rules compare the current declarations with a baseline the pull request cannot
edit: docs/PUBLIC_API.txt as the last release tag holds it.

The baseline is the highest vMAJOR.MINOR.PATCH tag that is an ancestor of HEAD
and does not point at HEAD itself, so a release commit is still compared with
the release before it. It is found in Git, never named by a file of the tree.
Release tags are protected on GitHub. No such tag is a failure, not a pass.

Since the baseline a declaration can only be added. Every addition needs an
active contract, an observed main-grid row, and an observed holdout row whose
arguments the main grid does not use, all bound to the current source. It is
recorded in docs/public_api_promotions.json, which check_public_api.py --write
maintains. An addition that no release holds yet can still change or go.
"""
from __future__ import annotations

import csv
import json
import math
import re
import subprocess
from pathlib import Path
from typing import Any

import _manifest
from _binary64 import double_key
from _tracked_modules import production_modules

MANIFEST_REL = "docs/PUBLIC_API.txt"
RECORD_REL = "docs/public_api_promotions.json"
RECORD_SCHEMA = "public-api-promotions/v1"
RELEASE_TAG = re.compile(r"v(\d+)\.(\d+)\.(\d+)")
ARGUMENTS = ("arg1", "arg2", "arg3", "arg4")

CONTRACTS = "benchmark/accuracy_contracts.csv"
GRID = "benchmark/probability_accuracy_grid.csv"
HOLDOUT = "benchmark/holdout/holdout_grid.csv"


class PromotionError(ValueError):
    """The baseline, the record or the evidence cannot be read."""


def _git(root: Path, *args: str) -> str:
    try:
        done = subprocess.run(["git", "-C", str(root), *args], capture_output=True, check=False)
    except OSError as exc:
        raise PromotionError(f"cannot run git: {exc}") from exc
    if done.returncode:
        detail = done.stderr.decode("utf-8", errors="replace").strip()
        raise PromotionError(f"git {' '.join(args)}: {detail}")
    return done.stdout.decode("utf-8-sig")


def rows_by_name(manifest: str, label: str) -> dict[str, str]:
    """{case-folded function name: manifest row}; a name listed twice is refused."""
    rows: dict[str, str] = {}
    for line in manifest.replace("\r\n", "\n").split("\n"):
        if not line or line.startswith("#"):
            continue
        fields = line.split("\t")
        if len(fields) != 4:
            raise PromotionError(f"{label}: not a declaration row: {line!r}")
        name = fields[2].casefold()
        if name in rows:
            raise PromotionError(f"{label}: duplicate public API name: {fields[2]}")
        rows[name] = line
    if not rows:
        raise PromotionError(f"{label}: no declarations")
    return rows


class Baseline:
    """The public API of the last release before HEAD."""

    def __init__(self, root: Path) -> None:
        head = _git(root, "rev-parse", "HEAD").strip()
        found: list[tuple[tuple[int, ...], str, str]] = []
        for tag in _git(root, "tag", "--merged", "HEAD").split():
            match = RELEASE_TAG.fullmatch(tag)
            if match:
                commit = _git(root, "rev-parse", f"refs/tags/{tag}^{{commit}}").strip()
                if commit != head:
                    found.append((tuple(int(part) for part in match.groups()), tag, commit))
        if not found:
            raise PromotionError(
                "no release tag before HEAD to compare with; fetch the full history and the "
                "tags (git fetch --tags; in a shallow clone git fetch --unshallow --tags)")
        _, self.tag, self.commit = max(found)
        self.rows = rows_by_name(_git(root, "show", f"{self.commit}:{MANIFEST_REL}"),
                                 f"{MANIFEST_REL} of {self.tag}")
        # A release before #192 has no record: nothing was promoted before it.
        listed = _git(root, "ls-tree", "--name-only", self.commit, "--", RECORD_REL).strip()
        self.promotions: list[dict[str, Any]] = (
            parse_record(_git(root, "show", f"{self.commit}:{RECORD_REL}"),
                         f"{RECORD_REL} of {self.tag}") if listed else [])


def parse_record(text: str, label: str = RECORD_REL) -> list[dict[str, Any]]:
    try:
        data = json.loads(text)
    except ValueError as exc:
        raise PromotionError(f"{label}: {exc}") from exc
    if (not isinstance(data, dict) or set(data) != {"schema", "promotions"}
            or data["schema"] != RECORD_SCHEMA or not isinstance(data["promotions"], list)
            or not all(isinstance(entry, dict) for entry in data["promotions"])):
        raise PromotionError(f"{label}: expected schema {RECORD_SCHEMA} and a promotions list")
    return data["promotions"]


def load_record(root: Path) -> list[dict[str, Any]]:
    path = root / RECORD_REL
    if not path.is_file():
        raise PromotionError(f"{RECORD_REL} is missing")
    return parse_record(path.read_text(encoding="utf-8"))


def incompatible(baseline: Baseline, current: dict[str, str]) -> list[str]:
    """Every declaration of the baseline that is gone or not the same."""
    findings = []
    for name, row in sorted(baseline.rows.items()):
        if name not in current:
            findings.append(f"removed since {baseline.tag}: {row}")
        elif current[name] != row:
            findings.append(f"changed since {baseline.tag}:\n    released: {row}"
                            f"\n    current:  {current[name]}")
    return findings


def additions(baseline: Baseline, current: dict[str, str]) -> list[str]:
    return [row for name, row in sorted(current.items()) if name not in baseline.rows]


def _read_csv(root: Path, rel: str) -> list[dict[str, str]]:
    with open(root / rel, encoding="utf-8-sig", newline="") as handle:
        return [{key: value or "" for key, value in row.items() if key}
                for row in csv.DictReader(handle)]


def _observed(row: dict[str, str]) -> bool:
    """True for a row with a finite observation; an expected error is not one."""
    if row.get("expected_error", "").strip():
        return False
    try:
        return all(math.isfinite(float(part)) for part in row.get("observed_vba", "").split(";"))
    except ValueError:
        return False


def _arguments(row: dict[str, str]) -> tuple[str, ...]:
    return tuple(double_key(row.get(field, "")) for field in ARGUMENTS)


def missing_evidence(root: Path, added: list[str]) -> list[str]:
    """What an added function still needs before it can enter the baseline."""
    if not added:
        return []
    # Reported, not raised: a missing file must not hide a finding of another rule.
    findings = [f"{rel} is missing; additions need it" for rel in (CONTRACTS, GRID, HOLDOUT)
                if not (root / rel).is_file()]
    if findings:
        return findings
    contracts = _read_csv(root, CONTRACTS)
    grid, holdout = _read_csv(root, GRID), _read_csv(root, HOLDOUT)
    active = {row.get("function", "") for row in contracts if row.get("status") == "active"}
    for line in added:
        name = line.split("\t")[2]
        function = name[len("K_STATS_"):]
        fitted = [row for row in grid if row.get("vba_kernel") == name
                  and row.get("function") == function]
        held = [row for row in holdout if row.get("vba_kernel") == name
                and row.get("function") == function]
        used = {_arguments(row) for row in fitted}
        if function not in active:
            findings.append(f"{name}: no active contract in {CONTRACTS}")
        if not any(row.get("evidence_set") == "main grid" and _observed(row) for row in fitted):
            findings.append(f"{name}: no observed main-grid row in {GRID}")
        if not any(_observed(row) and _arguments(row) not in used for row in held):
            findings.append(f"{name}: no observed row in {HOLDOUT} with arguments the "
                            "main grid does not use")
    # Observations of another source prove nothing about this one.
    base, registry = str(root), str(root / CONTRACTS)
    main_manifest = _manifest.load_manifest(base)
    problems = (["no observation manifest"] if main_manifest is None else
                _manifest.verify_source_binding(base, main_manifest, str(root / GRID),
                                                registry, carried=[]))
    findings += [f"main grid not bound to the current source: {text}" for text in problems]
    problems = _manifest.verify_holdout_binding(
        base, _manifest.load_holdout_manifest(base), str(root / HOLDOUT), registry, carried=[])
    findings += [f"holdout not bound to the current source: {text}" for text in problems]
    return findings


def build_entry(root: Path, baseline: Baseline, added: list[str],
                issues: dict[str, int]) -> dict[str, Any]:
    """The record of the additions since `baseline`; `issues` maps a function name to its issue."""
    return {
        "baseline_tag": baseline.tag,
        "baseline_commit": baseline.commit,
        "candidate_source": {rel: _manifest.normalized_hash(str(root / rel))
                             for rel in production_modules(root)},
        "additions": [{"issue": issues[row.split("\t")[2]], "declaration": row}
                      for row in added],
    }


def recorded_issues(entry: dict[str, Any] | None) -> dict[str, int]:
    """{function name: owning issue} of an entry; malformed additions are left out."""
    found: dict[str, int] = {}
    listed = entry.get("additions") if entry else None
    for item in listed if isinstance(listed, list) else []:
        if not isinstance(item, dict):
            continue
        issue, row = item.get("issue"), item.get("declaration")
        if type(issue) is int and issue > 0 and isinstance(row, str) and row.count("\t") == 3:
            found[row.split("\t")[2]] = issue
    return found


def current_entry(record: list[dict[str, Any]], baseline: Baseline) -> dict[str, Any] | None:
    """The entry that follows the promotions the last release already holds."""
    position = len(baseline.promotions)
    return record[position] if len(record) > position else None


def record_findings(root: Path, baseline: Baseline, record: list[dict[str, Any]],
                    added: list[str]) -> list[str]:
    released = len(baseline.promotions)
    if record[:released] != baseline.promotions:
        return [f"{RECORD_REL}: the promotions released in {baseline.tag} were edited or removed"]
    if len(record) > released + (1 if added else 0):
        return [f"{RECORD_REL}: records a promotion that adds nothing since {baseline.tag}; "
                "run --write"]
    if not added:
        return []
    entry = current_entry(record, baseline)
    issues = recorded_issues(entry)
    unrecorded = [row for row in added if row.split("\t")[2] not in issues]
    if entry is None or unrecorded:
        return [f"added since {baseline.tag} without a promotion record: {row}"
                for row in unrecorded]
    if entry != build_entry(root, baseline, added, issues):
        return [f"{RECORD_REL}: the promotion since {baseline.tag} does not match the current "
                "source and additions; run --write"]
    return []


def render_record(promotions: list[dict[str, Any]]) -> str:
    return json.dumps({"schema": RECORD_SCHEMA, "promotions": promotions}, indent=2) + "\n"
