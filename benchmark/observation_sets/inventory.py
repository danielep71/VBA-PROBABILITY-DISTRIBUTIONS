"""#499: the committed Excel observation sets that no dispatch of the workflow exports.

The Excel VBA Regression workflow exports the grids that ci/ExcelGridExport.psm1
knows by name: the five with their own inputs (main, holdout, holdout_older,
survival_boundary, tchi_large_df) and the study grids named in $StudyGridNames.
Every other committed observation was exported by hand, by an interactive
Export_ macro of its study, and keeps the value of the source it ran on until
someone runs it again.

This tool derives the list from the repository, so it cannot go stale:

  * the study grids with an Export_ macro of their own, from benchmark/*/*.bas;
  * the evidence sets of probability_accuracy_grid.csv that the main exporter
    does not fill (evidence_set other than "main grid"), with their row count;
  * for each set: the grid it lives in, its rows, the commit and date of the last
    change to its observed_vba cells (not to its references or layout), its macro, and whether a dispatch name exists for it.

    python inventory.py            write INVENTORY.md
    python inventory.py --check    fail if INVENTORY.md differs (the evidence suite)
"""
import argparse
import csv
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
ROOT = os.path.dirname(BENCH)
OUT = os.path.join(HERE, "INVENTORY.md")
MAIN = os.path.join(BENCH, "probability_accuracy_grid.csv")
PSM1 = os.path.join(ROOT, "ci", "ExcelGridExport.psm1")

# set name, study folder, study grid(s), macro module, macro. The main-grid
# evidence_set that carries copies of its rows is named where there is one.
SETS = (
    ("delta_seam_study", "delta_seam_study", ("delta_seam_grid.csv",),
     "M_STATS_PROBDIST_DELTA_SEAM.bas", "Export_Delta_Seam", "delta_seam_study"),
    ("beta_f_unbalanced", "beta_f_unbalanced", ("beta_f_unbalanced_grid.csv",),
     "M_STATS_PROBDIST_BETAF_UNBAL.bas", "Export_BetaF_Unbalanced", "beta_f_unbalanced"),
    ("beta_f_inverse", "beta_f_unbalanced", ("beta_f_inverse_grid.csv",),
     "M_STATS_PROBDIST_BETAF_INV.bas", "Export_BetaF_Inverse", "beta_f_inverse"),
    ("density_helpers", "density_helpers", (),
     "M_STATS_PROBDIST_DENSHELP.bas", "Export_DensityHelpers", "density_helpers"),
    ("cdf_large_shape", "cdf_large_shape", ("cdf_large_shape_grid.csv",),
     "M_STATS_PROBDIST_CDFLS.bas", "Export_CdfLargeShape", None),
    ("density_large_shape", "density_large_shape", ("density_large_shape_grid.csv",),
     "M_STATS_PROBDIST_DENS.bas", "Export_DensityLargeShape", None),
    ("excel_comparison", "excel_comparison", ("excel_comparison_grid.csv",),
     "M_STATS_PROBDIST_XLCMP.bas", "Export_ExcelComparison", None),
    ("logbeta_study", "logbeta_study", ("logbeta_switch_grid.csv",),
     "M_STATS_PROBDIST_LOGBETA_STUDY.bas", "Export_LogBeta_Study", None),
    ("loggamma_regimes_study", "loggamma_regimes_study",
     ("loggamma_regimes_grid.csv", "loggamma_regimes_holdout.csv"),
     "M_STATS_PROBDIST_LGREGIMES.bas", "Export_LogGammaRegimes", None),
)


def rows(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return max(0, sum(1 for line in f if line.strip()) - 1)


def git(*args):
    return subprocess.run(["git", "-C", ROOT, *args], capture_output=True, text=True,
                          check=False).stdout


def observed_column(rel, commit, only_set=None):
    """The observation cells of a file at a commit (every column named observed*,
    comma- or pipe-separated), in row order; the rows of one evidence set when
    only_set is given."""
    text = git("show", f"{commit}:{rel}").lstrip("\ufeff")
    if not text:
        return None
    lines = text.splitlines()
    delimiter = "|" if "|" in lines[0] else ","
    reader = csv.DictReader(lines, delimiter=delimiter)
    return [tuple(v for k, v in r.items() if k.startswith("observed"))
            for r in reader if only_set is None or r.get("evidence_set") == only_set]


def last_export(rel, only_set=None):
    """The commit and date of the last change to the observations of a file (or of
    the rows of one evidence set), not to its references or layout."""
    commits = git("log", "--format=%h", "--", rel).split()
    for i, commit in enumerate(commits):
        parent = commits[i + 1] if i + 1 < len(commits) else None
        now = observed_column(rel, commit, only_set)
        before = observed_column(rel, parent, only_set) if parent else None
        if now != before:
            date = git("log", "-1", "--format=%ad", "--date=short", commit).strip()
            return f"{commit} {date}"
    return "not tracked"


def macro_exists(folder, module, macro):
    path = os.path.join(BENCH, folder, module)
    if not os.path.exists(path):
        return False
    with open(path, encoding="latin-1") as f:
        return re.search(rf"^Public Sub {macro}\(", f.read(), re.M) is not None


def registered_names():
    with open(PSM1, encoding="utf-8", errors="replace") as f:
        text = f.read()
    block = text[text.index("$script:StudyGridNames"):]
    block = block[:block.index(")")]
    return set(re.findall(r'"([a-z0-9_]+)"', block)) | {
        "main", "holdout", "holdout_older", "survival_boundary", "tchi_large_df"}


def main_grid_counts():
    with open(MAIN, encoding="utf-8-sig", newline="") as f:
        counts = {}
        for r in csv.DictReader(f):
            counts[r["evidence_set"]] = counts.get(r["evidence_set"], 0) + 1
    return counts


def render():
    names = registered_names()
    counts = main_grid_counts()
    out = ["# Observation sets that no dispatch exports (#499)", "",
           "Generated by `inventory.py` from the repository; do not edit. A set listed here keeps",
           "the value of the source it was last exported from until its macro is run again.", "",
           "| Set | Study grid | Rows | Rows in `probability_accuracy_grid.csv` | Observations last changed | "
           "Macro | Dispatch name |",
           "| --- | --- | ---: | ---: | --- | --- | --- |"]
    unexported_rows = 0
    for name, folder, grids, module, macro, main_set in SETS:
        grid_text = ", ".join(f"`{g}`" for g in grids) or "none (rows live only in the main grid)"
        grid_rows = sum(rows(os.path.join(BENCH, folder, g)) for g in grids)
        copies = counts.get(main_set, 0) if main_set else 0
        unexported_rows += copies
        if grids:
            changed = max((last_export(f"benchmark/{folder}/{g}") for g in grids),
                          key=lambda v: v.split()[-1])
        else:
            changed = last_export("benchmark/probability_accuracy_grid.csv", main_set)
        flag = "yes" if macro_exists(folder, module, macro) else "MISSING"
        dispatch = "yes" if name in names else "none"
        out.append(f"| `{name}` | {grid_text} | {grid_rows or '-'} | {copies or '-'} | {changed} "
                   f"| `{macro}` ({flag}) | {dispatch} |")
    main_only = {k: v for k, v in counts.items() if k != "main grid"}
    out += ["", f"The main exporter fills the rows whose `evidence_set` is `main grid` "
                f"({counts.get('main grid', 0)} of {sum(counts.values())}). The other "
                f"{sum(main_only.values())} rows ("
                + ", ".join(f"`{k}` {v}" for k, v in sorted(main_only.items()))
                + ") are copies of rows of the study grids above, or, for `density_helpers`, "
                "rows filled in place by the macro of that set.",
           "", f"Copies in the main grid that no dispatch refreshes: {unexported_rows}.", ""]
    return "\n".join(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    text = render()
    if a.check:
        with open(OUT, encoding="utf-8") as f:
            if f.read() != text:
                print("FAIL: INVENTORY.md differs from inventory.py; run it")
                return 1
        print("PASS: INVENTORY.md matches the repository")
        return 0
    with open(OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
