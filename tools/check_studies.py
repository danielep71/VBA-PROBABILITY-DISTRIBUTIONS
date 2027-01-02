#!/usr/bin/env python3
"""Keep the index of the numerical studies complete and current (#294).

``benchmark/studies.json`` holds one entry per study folder of ``benchmark/``:

- ``study``: the folder name;
- ``issues``: the issues the study answers, ascending, empty when it has none;
- ``scope``: the functions and the regime it covers, in a few words;
- ``status``: one of the values of ``STATUSES`` below;
- ``excel_run``: the latest Excel run the current result rests on, or one of
  the words of ``EXCEL`` below;
- ``result``: the file that holds the current result, relative to ``benchmark/``.

``benchmark/STUDIES.md`` is generated from it. The check fails when:

- a folder of ``benchmark/`` with a tracked file has no entry, or an entry has
  no folder;
- an entry is malformed, repeated or out of order;
- the result file is not tracked;
- an Excel run is cited neither in the study's own files nor in its result
  file, so a mistyped run number does not pass;
- ``STUDIES.md`` differs from what the registry renders.

It does not judge whether a status is right: that is read in the result file.

    python3 tools/check_studies.py            check
    python3 tools/check_studies.py --write    rebuild STUDIES.md
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import Any

BENCHMARK = "benchmark"
REGISTRY = f"{BENCHMARK}/studies.json"
INDEX = f"{BENCHMARK}/STUDIES.md"

STATUSES = {
    "adopted": "Its rule, kernel or limit is in the library.",
    "accepted with exceptions": "Rejected by its registered rules, then accepted by a "
                                "maintainer's decision recorded in the result.",
    "rejected": "Its candidate is not in the library; the record is kept.",
    "contracts": "It set or confirmed accuracy contracts; it changed no kernel.",
    "holdout": "Independent points that confirm the contracts.",
    "references": "It examined how reference values are computed, not the library.",
    "measurement": "It measured; no candidate was judged.",
    "maintained": "It is kept current and generates a page or a record.",
    "superseded": "A later study replaces its result; kept as history.",
}
EXCEL = {
    "renewed": "The observations are exported again with later evidence exports; the history "
               "of the grid gives the last one.",
    "not recorded": "Exported in Excel by hand, before run numbers were recorded.",
    "none": "It needs no Excel run.",
}
KEYS = ["study", "issues", "scope", "status", "excel_run", "result"]
RUN = re.compile(r"[0-9]{11}")
TEXT_SUFFIXES = (".md", ".json", ".txt")


def tracked(root: Path) -> list[str]:
    """Tracked files of benchmark/ that exist in the working tree."""
    out = subprocess.run(["git", "ls-files", "-z", "--", BENCHMARK], cwd=root,
                         capture_output=True, check=True).stdout.decode("utf-8")
    return [name for name in out.split("\0") if name and (root / name).is_file()]


def folders(files: Sequence[str]) -> list[str]:
    return sorted({name.split("/")[1] for name in files if name.count("/") >= 2})


def entry_findings(entry: Any, root: Path, files: Sequence[str]) -> list[str]:
    """What is wrong with one entry, apart from its place in the list."""
    if not isinstance(entry, dict) or list(entry) != KEYS:
        return [f"an entry must hold exactly {', '.join(KEYS)}, in this order: {entry!r}"]
    study = entry["study"]
    found = []
    issues = entry["issues"]
    if not (isinstance(issues, list) and all(type(n) is int and n > 0 for n in issues)
            and issues == sorted(set(issues))):
        found.append(f"{study}: issues must be ascending issue numbers, each once")
    scope = entry["scope"]
    if not (isinstance(scope, str) and scope.strip()) or "\n" in scope:
        found.append(f"{study}: scope must be a non-empty text on one line")
    if entry["status"] not in STATUSES:
        found.append(f"{study}: unknown status {entry['status']!r}; known: {', '.join(STATUSES)}")
    result = f"{BENCHMARK}/{entry['result']}"
    if result not in files:
        found.append(f"{study}: the result file {result} is not tracked")
    run = str(entry["excel_run"])
    if run not in EXCEL:
        own = [name for name in files if name.endswith(TEXT_SUFFIXES)
               and (name.startswith(f"{BENCHMARK}/{study}/") or name == result)]
        if not RUN.fullmatch(run):
            found.append(f"{study}: excel_run must be a run number of 11 digits or one of: "
                         f"{', '.join(EXCEL)}; got {run!r}")
        elif not any(run in (root / name).read_text(encoding="utf-8") for name in own):
            found.append(f"{study}: Excel run {run} is cited neither in the study's files nor "
                         "in its result file")
    return found


def registry_findings(data: Any, root: Path, files: Sequence[str]) -> list[str]:
    if not isinstance(data, dict) or data.get("schema_version") != 1 \
            or not isinstance(data.get("studies"), list):
        return [f"{REGISTRY}: needs schema_version 1 and a list of studies"]
    found = []
    for entry in data["studies"]:
        found += entry_findings(entry, root, files)
    if found:
        return found
    names = [entry["study"] for entry in data["studies"]]
    present = folders(files)
    found += [f"{name}: study folder without an entry in {REGISTRY}"
              for name in present if name not in names]
    found += [f"{name}: entry without a study folder in {BENCHMARK}/"
              for name in names if name not in present]
    if names != sorted(set(names)):
        found.append(f"{REGISTRY}: entries must be in alphabetical order, each study once")
    return found


def render(data: dict[str, Any], files: Sequence[str]) -> str:
    lines = [
        "# Index of the numerical studies",
        "",
        "Generated from [`studies.json`](studies.json) by `tools/check_studies.py --write`; do not "
        "edit. The static checks fail when a study folder is missing here (#294). How a study is "
        "run and judged is in the [methodology guide](../docs/methodology/README.md).",
        "",
        "The registered rules, the figures and the limits of each study are in its own files. "
        "This page only says where to look.",
        "",
        "| Study | Issue | Scope | Status | Excel run | Current result |",
        "| --- | --- | --- | --- | --- | --- |",
    ]
    for entry in data["studies"]:
        study, result = entry["study"], entry["result"]
        readme = f"{study}/README.md"
        target = readme if f"{BENCHMARK}/{readme}" in files else f"{study}/"
        issues = ", ".join(f"#{number}" for number in entry["issues"]) or "-"
        shown = result.removeprefix(f"{study}/")
        scope = entry["scope"].replace("|", "\\|")
        lines.append(f"| [`{study}`]({target}) | {issues} | {scope} | {entry['status']} "
                     f"| {entry['excel_run']} | [`{shown}`]({result}) |")
    lines += ["", "## Status", "", "| Status | Meaning |", "| --- | --- |"]
    lines += [f"| {name} | {meaning} |" for name, meaning in STATUSES.items()]
    lines += ["", "## Excel run", "",
              "The number is the run of the Excel VBA Regression workflow, or of a profile "
              "workflow, that the current result rests on. Three words stand in for it:", "",
              "| Word | Meaning |", "| --- | --- |"]
    lines += [f"| {name} | {meaning} |" for name, meaning in EXCEL.items()]
    return "\n".join(lines) + "\n"


def check(root: Path, write: bool = False) -> list[str]:
    files = tracked(root)
    path = root / REGISTRY
    if not path.is_file():
        return [f"{REGISTRY} is missing"]
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        return [f"{REGISTRY}: not valid JSON: {error}"]
    found = registry_findings(data, root, files)
    if found:
        return found
    text, index = render(data, files), root / INDEX
    if write:
        index.write_text(text, encoding="utf-8", newline="\n")
    elif not index.is_file() or index.read_text(encoding="utf-8") != text:
        return [f"{INDEX} is not current; run python3 tools/check_studies.py --write"]
    return []


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Check or rebuild the index of the studies.")
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1],
                        help="repository root")
    parser.add_argument("--write", action="store_true", help=f"rebuild {INDEX}")
    args = parser.parse_args(argv)
    found = check(args.root.resolve(), args.write)
    for finding in found:
        print(f"ERROR: {finding}")
    if found:
        return 1
    print(f"{INDEX} {'written' if args.write else 'is complete and current'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
