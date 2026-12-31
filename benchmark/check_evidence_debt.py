"""Check the evidence-debt registry against the release context (#193).

benchmark/evidence_debt.json is the only way a main-grid row without a
disposition, or a survival reference below the floor, can stay in the tree. This
check resolves the last release and the one being prepared from Git and VERSION,
reads every version of the registry up to HEAD, and refuses malformed, expired,
extended or widened debt (rules: _evidence_debt.py). Whether each registered row
is still owed is decided by the gate that measures it: check_grid_coverage.py,
compute_errors.py or check_survival_references.py.

--draft prints an entry for every main-grid row that has no disposition and is
not registered yet. It writes nothing: the entry is pasted into the registry and
reviewed. The procedure is in COVERAGE.md.

    python check_evidence_debt.py
    python check_evidence_debt.py --draft ID --owner NAME --issue N --expiry vX.Y.Z --reason "..."
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import _evidence_debt as debt
from check_grid_coverage import evaluate_paths, identity_key, normalized_hash

HERE = Path(__file__).resolve().parent


def draft(root: Path, args: argparse.Namespace, context: debt.ReleaseContext,
          entries: list[debt.Entry]) -> debt.Entry:
    bench = root / "benchmark"
    result = evaluate_paths(bench / debt.MAIN_GRID, bench / "accuracy_contracts.csv",
                            bench / "accuracy_row_exemptions.json")
    if result["errors"]:
        raise debt.DebtError("main-grid coverage is invalid: " + "; ".join(result["errors"]))
    held = {debt.row_identity(e, row) for e in entries for row in e["rows"]}
    rows = [row for row in sorted(result["missing_identity_objects"], key=identity_key)
            if ("coverage", *identity_key(row)) not in held]
    if not rows:
        raise debt.DebtError("every main-grid row has a disposition or is registered")
    commit = debt._git(root, "rev-parse", f"refs/tags/{debt._name(context.last)}^{{commit}}").strip()
    return {"id": args.draft, "kind": "coverage", "owner": args.owner, "issue": args.issue,
            "reason": args.reason, "expiry": args.expiry, "grid": debt.MAIN_GRID,
            "source": {"commit_sha": commit,
                       "production_modules": {
                           path.relative_to(root).as_posix(): normalized_hash(path)
                           for path in sorted((root / "src" / "modules").glob("*.bas"))},
                       "grid_sha256": normalized_hash(bench / debt.MAIN_GRID)},
            "rows": rows}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    parser.add_argument("--root", type=Path, default=HERE.parent)
    parser.add_argument("--draft", metavar="ID", help="print an entry for the open coverage gaps")
    parser.add_argument("--owner")
    parser.add_argument("--issue", type=int)
    parser.add_argument("--expiry", metavar="vX.Y.Z")
    parser.add_argument("--reason")
    args = parser.parse_args(argv)
    if args.draft and None in (args.owner, args.issue, args.expiry, args.reason):
        parser.error("--draft needs --owner, --issue, --expiry and --reason")
    root = args.root.resolve()
    try:
        context = debt.ReleaseContext(root)
        entries = debt.load(root)
        if args.draft:
            entry = draft(root, args, context, entries)
            debt.parse(json.dumps({"schema": debt.SCHEMA, "entries": [*entries, entry]}))
            problems = debt.findings(root, [entry], context)
            if not problems:
                print(json.dumps(entry, indent=2, ensure_ascii=False))
                return 0
        else:
            problems = debt.findings(root, entries, context)
    except debt.DebtError as exc:
        problems = [str(exc)]
    if problems:
        print("FAIL: evidence debt")
        for problem in problems:
            print("  - " + problem)
        return 1
    owed = {kind: sum(len(e["rows"]) for e in entries if e["kind"] == kind) for kind in debt.KINDS}
    print(f"PASS: evidence debt ({context}; "
          + ", ".join(f"{count} {kind} row(s)" for kind, count in owed.items()) + ")")
    for entry in entries:
        print(f"  {entry['id']}: {len(entry['rows'])} {entry['kind']} row(s), #{entry['issue']}, "
              f"{entry['owner']}, expires with {entry['expiry']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
