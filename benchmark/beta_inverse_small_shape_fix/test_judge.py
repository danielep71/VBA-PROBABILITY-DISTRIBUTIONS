"""#518: judge.py must not pass a holdout with missing rows or observations.

Starts from the record of the rejected candidate with the library's observations
replaced by Excel's, where K1 to K3 hold, then sets one observation to ERROR,
leaves one blank, or removes one row.
"""
import contextlib
import csv
import io
import os
import shutil
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import judge as J  # noqa: E402

RECORD = os.path.join(HERE, "rejected_candidate_47396998424")


def grid(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    return rows, list(rows[0])


def write(path, rows, fields):
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)


def verdicts(directory):
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        J.main(["--artifact", directory])
    return {line.split()[0]: line.rstrip().endswith("held") for line in out.getvalue().splitlines()
            if line[:2] in ("K1", "K2", "K3") and line.rstrip().endswith(("held", "FAILED"))}


def as_excel(rows):
    for r in rows:
        r["observed_kstats"] = r["observed_excel"]
    return rows


def mutated(rel=None, change=None):
    """A copy of the record where the library answers as Excel does, then one change."""
    tmp = tempfile.mkdtemp()
    directory = os.path.join(tmp, "a")
    shutil.copytree(RECORD, directory)
    for name in (J.FRESH, J.STUDY_GRID):
        path = os.path.join(directory, "grids", "benchmark", name)
        rows, fields = grid(path)
        write(path, as_excel(rows), fields)
    if rel:
        path = os.path.join(directory, "grids", "benchmark", rel)
        rows, fields = grid(path)
        write(path, change(rows), fields)
    return tmp, directory


def set_first(column, value):
    def change(rows):
        rows[0][column] = value
        return rows
    return change


def main():
    failures = []
    tmp, directory = mutated()
    try:
        base = verdicts(directory)
    finally:
        shutil.rmtree(tmp)
    if not all(base.get(k) for k in ("K1", "K2", "K3")):
        failures.append(f"baseline: K1 to K3 should hold, got {base}")
    cases = [
        ("K3", J.STUDY_GRID, set_first("observed_kstats", "ERROR"), "study library ERROR"),
        ("K3", J.STUDY_GRID, set_first("observed_excel", ""), "study Excel blank"),
        ("K3", J.STUDY_GRID, lambda rows: rows[1:], "study row missing"),
        ("K1", J.FRESH, set_first("observed_excel", "ERROR"), "fresh Excel ERROR"),
        ("K2", J.FRESH, lambda rows: rows[1:], "fresh row missing"),
    ]
    for rule, rel, change, name in cases:
        tmp, directory = mutated(rel, change)
        try:
            got = verdicts(directory)
        finally:
            shutil.rmtree(tmp)
        if got.get(rule) is not False:
            failures.append(f"{name}: {rule} should fail, got {got}")
    for f in failures:
        print("FAIL:", f)
    if failures:
        return 1
    print(f"PASS: judge.py fails K1 to K3 on incomplete holdouts ({len(cases)} mutations)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
