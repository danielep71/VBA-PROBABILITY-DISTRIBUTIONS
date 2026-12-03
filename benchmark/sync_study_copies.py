"""
Keep the main-grid copies of a study grid on the study's references (#493).

Some rows of probability_accuracy_grid.csv are copies of a study grid's rows:
their evidence_set names the study. The study grid owns their reference. #159
re-based the study grid beta_f_unbalanced at the exact binary64 arguments, but
its main-grid copies kept the references of before: 32 of 48 differed, by up to
1.8E-12 relative, and the Excel floor comparison (#493) took two of them for
points where the library was less accurate than Excel.

A copy is matched to its study row by function and the argument tokens. The
tool refuses, writing nothing, when a copy has no study row or has two.

    python sync_study_copies.py            # report
    python sync_study_copies.py --check    # fail when a copy differs (the evidence suite)
    python sync_study_copies.py --write    # patch the reference cells and record each change

With --write only the reference cell of each differing row changes; every other
byte of the grid is kept, and one line per change is appended to
study_reference_rebase.csv. The main grid is bound by its manifest, so the
change is committed with a fresh Excel export that rebinds it (PROVENANCE.md).
"""
import argparse
import csv
import io
import os
import sys
from decimal import Decimal

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from _study_merge import RECORD, RECORD_FIELDS  # noqa: E402

MAIN = "probability_accuracy_grid.csv"
STUDIES = {"beta_f_unbalanced": "beta_f_unbalanced/beta_f_unbalanced_grid.csv",
           "cdf_large_shape": "cdf_large_shape/cdf_large_shape_grid.csv"}
ARGS = ("arg1", "arg2", "arg3", "arg4")
ISSUE = "#493"


class SyncError(RuntimeError):
    pass


def key(row):
    return (row["function"],) + tuple(row.get(a, "") or "" for a in ARGS)


def read(rel, root=HERE):
    with open(os.path.join(root, rel), encoding="utf-8-sig", newline="") as f:
        return f.read()


def differences(root=HERE):
    """[(line number, main row, study reference)] for every copy that differs."""
    main = list(csv.DictReader(io.StringIO(read(MAIN, root))))
    out = []
    for study, rel in STUDIES.items():
        index = {}
        for r in csv.DictReader(io.StringIO(read(rel, root))):
            index.setdefault(key(r), []).append(r)
        for number, r in enumerate(main, 2):
            if r["evidence_set"] != study:
                continue
            found = index.get(key(r), [])
            if len(found) != 1:
                raise SyncError(f"{MAIN} line {number}: {len(found)} rows of {rel} match "
                                f"{r['function']}({';'.join(key(r)[1:])})")
            if found[0]["reference"] != r["reference"]:
                out.append((number, r, found[0]["reference"]))
    return out


def patch(text, changes):
    """The main grid with each changed reference cell replaced, nothing else."""
    lines = text.split("\n")
    header = lines[0].lstrip("﻿").split(",")
    column = header.index("reference")
    for number, row, new in changes:
        fields = lines[number - 1].split(",")
        if fields[column] != row["reference"] or len(fields) != len(header):
            raise SyncError(f"{MAIN} line {number} is not a plain row")
        fields[column] = new
        lines[number - 1] = ",".join(fields)
    return "\n".join(lines)


def record(changes, root=HERE):
    path = os.path.join(root, os.path.relpath(RECORD, HERE))
    with open(path, "a", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=RECORD_FIELDS, lineterminator="\n")
        for number, row, new in changes:
            old = Decimal(row["reference"])
            change = abs(Decimal(new) / old - 1)
            w.writerow({"grid": MAIN, "row": number, "function": row["function"],
                        "arguments": "|".join(row[a] for a in ARGS if row.get(a)),
                        "regime": row.get("regime", ""), "old_reference": row["reference"],
                        "new_reference": new, "relative_change": f"{change:.4g}",
                        "issue": ISSUE})


def main(argv=None, root=HERE):
    ap = argparse.ArgumentParser(description=(__doc__ or "").strip().split("\n")[0])
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--check", action="store_true")
    mode.add_argument("--write", action="store_true")
    a = ap.parse_args(argv)
    try:
        changes = differences(root)
    except SyncError as exc:
        print(f"FAIL: {exc}")
        return 1
    for number, row, new in changes:
        print(f"  line {number} {row['function']}: {row['reference']} -> {new}")
    if a.write and changes:
        path = os.path.join(root, MAIN)
        with open(path, encoding="utf-8", newline="") as f:
            text = f.read()
        # Patch in memory first: a row patch() refuses leaves the grid untouched.
        try:
            patched = patch(text, changes)
        except SyncError as exc:
            print(f"FAIL: {exc}; nothing written")
            return 1
        with open(path, "w", encoding="utf-8", newline="") as f:
            f.write(patched)
        record(changes, root)
        print(f"patched {len(changes)} reference(s) in {MAIN}; recorded in study_reference_rebase.csv")
        return 0
    if changes:
        print(f"{'FAIL' if a.check else 'REPORT'}: {len(changes)} main-grid copy(ies) differ "
              "from their study grid")
        return 1 if a.check else 0
    print("PASS: every main-grid copy holds its study grid's reference")
    return 0


if __name__ == "__main__":
    sys.exit(main())
