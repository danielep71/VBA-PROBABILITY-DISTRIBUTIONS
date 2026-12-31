"""
Fail-closed disposition checker for the main accuracy grid (issue #22).

Every `evidence_set = main grid` row must be claimed by an active or
characterization contract, or by a final explicit row exemption.  A row without
either fails, unless evidence_debt.json registers that exact row as coverage debt
under the rules of _evidence_debt.py (#193); it is then reported as KNOWN
COVERAGE DEBT.  A registered row that is no longer owed fails too.

Row identity is the one every grid tool shares (#90): _grid_safety.canonical_key,
built on _binary64.double_key. A main-grid row that this key cannot place as a
valid identity - a blank function or regime, surrounding whitespace in a key
field, or an argument double_key marks as non-finite or unparsable - is a
blocking error, not a row with a private identity of its own.

Run:
    python check_grid_coverage.py                    (writes coverage_summary.md)
    python check_grid_coverage.py --check-summary    (what the gate runs)
"""
import argparse
import csv
import hashlib
import json
import os
import sys
from collections import Counter
from pathlib import Path

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from _evidence_debt import accepted  # noqa: E402
from _grid_safety import canonical_key  # noqa: E402

EXEMPTION_SCHEMA = "accuracy-row-exemptions/v1"
CONTRACT_STATUSES = {"active", "characterization_only"}
EXEMPTION_STATUS = "active"
ARG_FIELDS = ("arg1", "arg2", "arg3", "arg4")


def normalized_hash(path):
    """SHA-256 over LF-normalized bytes, matching the provenance policy."""
    data = open(path, "rb").read().replace(b"\r\n", b"\n").replace(b"\r", b"\n")
    return "sha256:" + hashlib.sha256(data).hexdigest()


IDENTITY_FIELDS = ("function", "arg1_bits", "arg2_bits", "arg3_bits", "arg4_bits",
                   "regime", "evidence_set")


def row_identity(row):
    """The JSON-serializable form of _grid_safety.canonical_key(row).

    identity_key(row_identity(row)) == canonical_key(row) for every row, so
    the gate, the writers and the audit key a row identically. Whether that
    identity is acceptable on the main grid is identity_problem's question."""
    try:
        return dict(zip(IDENTITY_FIELDS, canonical_key(row)))
    except KeyError as exc:
        raise ValueError(f"row has no {exc.args[0]!r} column") from None


def identity_problem(identity):
    """Why a row identity cannot carry a disposition, or None if it can.

    Every other grid tool keys a blank regime as '' rather than 'all', and
    keeps key fields verbatim, so the gate refuses such rows instead of
    reading them under an identity no other tool would give them. A marked
    argument ('?' + token, from double_key) is a token VBA Val() never
    turns into a finite Double."""
    if not identity["function"] or not identity["regime"]:
        return "row has a blank function or regime"
    for field in ("function", "regime", "evidence_set"):
        value = identity[field] or ""
        if value != value.strip():
            return f"{field} {value!r} has surrounding whitespace"
    for field in ARG_FIELDS:
        bits = identity[field + "_bits"]
        if bits.startswith("?"):
            return f"non-finite or unparsable argument {field} {bits[1:]!r}"
    return None


def identity_key(identity):
    return tuple(identity[k] for k in IDENTITY_FIELDS)


def _identity_from_json(value):
    required = IDENTITY_FIELDS
    if not isinstance(value, dict) or any(k not in value for k in required):
        raise ValueError("identity is missing canonical fields")
    for field in ("arg1_bits", "arg2_bits", "arg3_bits", "arg4_bits"):
        bits = value[field]
        if bits and (len(bits) != 16 or any(c not in "0123456789abcdef" for c in bits)):
            raise ValueError(f"invalid binary64 field {field}")
    return {k: str(value[k]) for k in required}


def _load_json(path, description):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f), []
    except FileNotFoundError:
        return None, [f"missing {description}: {os.path.basename(path)}"]
    except (OSError, ValueError) as exc:
        return None, [f"malformed {description}: {type(exc).__name__}: {exc}"]


def _load_exemptions(path):
    data, errors = _load_json(path, "row-exemption registry")
    if errors:
        return [], errors
    if not isinstance(data, dict) or data.get("schema_version") != EXEMPTION_SCHEMA:
        return [], [f"row-exemption schema must be {EXEMPTION_SCHEMA!r}"]
    values = data.get("exemptions")
    if not isinstance(values, list):
        return [], ["row-exemption registry must contain an exemptions list"]
    return values, []


def evaluate_coverage(rows, contracts, exemptions):
    """Classify main-grid rows and validate every explicit exemption."""
    errors = []
    contract_keys = {
        ((c.get("function") or "").strip(), (c.get("regime") or "all").strip())
        for c in contracts if (c.get("status") or "").strip() in CONTRACT_STATUSES
    }

    main = []
    for index, row in enumerate(rows, start=2):
        if (row.get("evidence_set") or "").strip() != "main grid":
            continue
        try:
            ident = row_identity(row)
        except ValueError as exc:
            errors.append(f"grid row {index}: {exc}")
            continue
        problem = identity_problem(ident)
        if problem:
            errors.append(f"grid row {index}: {problem}")
            continue
        main.append((row, ident, identity_key(ident)))

    # identity_problem has already refused blank and untrimmed key fields, so
    # the identity's function and regime are the row's, verbatim.
    unclaimed = [(row, ident, key) for row, ident, key in main
                 if (ident["function"], ident["regime"]) not in contract_keys]
    unclaimed_keys = Counter(key for _, _, key in unclaimed)
    duplicate_missing = [key for key, count in unclaimed_keys.items() if count > 1]
    if duplicate_missing:
        errors.append(f"{len(duplicate_missing)} duplicate unclaimed canonical identity(ies)")

    exemption_keys = set()
    exemption_ids = set()
    for pos, exemption in enumerate(exemptions, start=1):
        if not isinstance(exemption, dict):
            errors.append(f"exemption {pos}: entry is not an object")
            continue
        exemption_id = str(exemption.get("exemption_id") or "").strip()
        if not exemption_id:
            errors.append(f"exemption {pos}: exemption_id is required")
        elif exemption_id in exemption_ids:
            errors.append(f"duplicate exemption_id {exemption_id!r}")
        exemption_ids.add(exemption_id)
        if exemption.get("status") != EXEMPTION_STATUS:
            errors.append(f"exemption {exemption_id or pos}: unknown status "
                          f"{exemption.get('status')!r}")
        for field in ("reason", "owner", "review_policy"):
            if not str(exemption.get(field) or "").strip():
                errors.append(f"exemption {exemption_id or pos}: {field} is required")
        try:
            key = identity_key(_identity_from_json(exemption.get("identity")))
        except (ValueError, TypeError) as exc:
            errors.append(f"exemption {exemption_id or pos}: {exc}")
            continue
        if key in exemption_keys:
            errors.append(f"duplicate/conflicting exemption identity in {exemption_id or pos}")
        exemption_keys.add(key)
        if key not in unclaimed_keys:
            errors.append(f"stale exemption {exemption_id or pos}: matches no unclaimed main-grid row")

    claimed = [(row, ident, key) for row, ident, key in main
               if (ident["function"], ident["regime"]) in contract_keys]
    exempt = [(row, ident, key) for row, ident, key in unclaimed if key in exemption_keys]
    missing = [(row, ident, key) for row, ident, key in unclaimed if key not in exemption_keys]
    return {
        "total_rows": len(rows),
        "main_rows": len(main),
        "claimed_rows": len(claimed),
        "exempt_rows": len(exempt),
        "missing_rows": len(missing),
        "main_identities": Counter(key for _, _, key in main),
        "missing_identities": Counter(key for _, _, key in missing),
        "missing_identity_objects": [ident for _, ident, _ in missing],
        "missing_groups": Counter((ident["function"], ident["regime"])
                                  for _, ident, _ in missing),
        "errors": errors,
    }


def validate_strict(result):
    errors = list(result["errors"])
    if result["missing_rows"]:
        errors.append(f"{result['missing_rows']} main-grid row(s) have no contract or exemption")
    return errors


def validate(result, entries, problems):
    """Refuse every gap that no accepted debt entry covers, and every stale entry.

    entries and problems are what _evidence_debt.accepted(root, "coverage")
    returned: when it found a problem it accepts no entry, so the gaps fail."""
    if not entries:
        return problems + validate_strict(result)
    errors = problems + result["errors"]
    owed = Counter(identity_key(row) for entry in entries for row in entry["rows"])
    unregistered = result["missing_identities"] - owed
    if unregistered:
        errors.append(f"{sum(unregistered.values())} main-grid row(s) have no contract, "
                      "exemption or registered debt")
    for entry in entries:
        stale = [row for row in entry["rows"]
                 if identity_key(row) not in result["missing_identities"]]
        if stale:
            errors.append(f"debt {entry['id']}: {len(stale)} row(s) are no longer a gap of the "
                          "main grid; delete them from evidence_debt.json")
    return errors


def coverage_mode(result):
    return "registered debt" if result["missing_rows"] else "strict"


def summary_markdown(result, errors):
    mode = "strict" if errors else coverage_mode(result)
    lines = [
        "# Main-grid disposition summary",
        "",
        "Generated by `check_grid_coverage.py` from canonical binary64 row identities.",
        "",
        f"- mode: `{mode}`",
        f"- total grid rows: {result['total_rows']:,}",
        f"- main-grid rows: {result['main_rows']:,}",
        f"- claimed main-grid rows: {result['claimed_rows']:,}",
        f"- explicitly exempt main-grid rows: {result['exempt_rows']:,}",
        f"- missing main-grid dispositions: {result['missing_rows']:,}",
        "",
    ]
    if mode == "registered debt":
        lines += [f"> **KNOWN COVERAGE DEBT — {result['missing_rows']:,} unresolved row(s).** "
                  "Registered in `evidence_debt.json` until its expiry; not a contract, exemption, "
                  "or completeness PASS.", ""]
    elif not result["missing_rows"] and not errors:
        lines += ["> **STRICT COVERAGE COMPLETE.** Every main-grid row has a final disposition.", ""]
    if result["missing_groups"]:
        lines += ["| Missing function | Regime | Rows |", "|---|---|---:|"]
        for (function, regime), count in sorted(result["missing_groups"].items()):
            lines.append(f"| {function} | {regime} | {count} |")
        lines.append("")
    if errors:
        lines += ["## Blocking diagnostics", ""] + [f"- {error}" for error in errors] + [""]
    return "\n".join(lines)


def evaluate_paths(grid_path, contracts_path, exemptions_path):
    with open(grid_path, newline="") as f:
        rows = list(csv.DictReader(f))
    with open(contracts_path, newline="") as f:
        contracts = list(csv.DictReader(f))
    exemptions, exemption_errors = _load_exemptions(exemptions_path)
    result = evaluate_coverage(rows, contracts, exemptions)
    result["errors"] = exemption_errors + result["errors"]
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--grid", default=os.path.join(HERE, "probability_accuracy_grid.csv"))
    ap.add_argument("--contracts", default=os.path.join(HERE, "accuracy_contracts.csv"))
    ap.add_argument("--exemptions", default=os.path.join(HERE, "accuracy_row_exemptions.json"))
    ap.add_argument("--out", default=os.path.join(HERE, "coverage_summary.md"))
    ap.add_argument("--check-summary", action="store_true")
    args = ap.parse_args()

    result = evaluate_paths(args.grid, args.contracts, args.exemptions)
    errors = validate(result, *accepted(Path(HERE).parent, "coverage"))

    rendered = summary_markdown(result, errors)
    if args.check_summary:
        try:
            committed = open(args.out, encoding="utf-8").read()
        except OSError as exc:
            errors.append(f"cannot read committed coverage summary: {exc}")
        else:
            if committed != rendered:
                errors.append("coverage_summary.md is stale; regenerate it")
    else:
        with open(args.out, "w", encoding="utf-8", newline="\n") as f:
            f.write(rendered)

    print(f"coverage: total={result['total_rows']} main={result['main_rows']} "
          f"claimed={result['claimed_rows']} exempt={result['exempt_rows']} "
          f"missing={result['missing_rows']}")
    for error in errors:
        print("  - " + error)
    if errors:
        raise SystemExit(1)
    if result["missing_rows"]:
        print(f"KNOWN COVERAGE DEBT: {result['missing_rows']} unresolved row(s), all registered; "
              "completeness remains unresolved")
    else:
        print("strict coverage complete")


if __name__ == "__main__":
    main()
