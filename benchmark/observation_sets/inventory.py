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

# set name, study folder, study grid(s), macro module, macro, the main-grid
# evidence_set that carries copies of its rows (where there is one).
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


# Why the observations of a study grid are kept as they are, decided on
# 2026-12-04 (#499): none of them is read by the accuracy gate or by any check
# of the evidence suite. The main-grid copies of the first four sets, which
# the gate reads, are filled by the main exporter since #499.
RETIRED = {
    "delta_seam_study": "record of the LogGammaDelta seam study; its 233 main-grid copies are exported",
    "beta_f_unbalanced": "record of the study; references kept current by sync_study_copies.py, "
                         "its 48 main-grid copies are exported",
    "beta_f_inverse": "record of the study; its 44 main-grid copies are exported",
    "density_helpers": "no study grid: its 31 rows are in the main grid and exported",
    "cdf_large_shape": "record of the study; only its references are read "
                       "(check_survival_references.py, sync_study_copies.py)",
    "density_large_shape": "record of the study; read only by its own analyzer and as a "
                           "fidelity record of #163",
    "excel_comparison": "record of the 29-case comparison, superseded by the floor grid of #493; "
                        "the demo reads its labels and references only",
    "logbeta_study": "record of the study; read only by its own analyzer and as a fidelity record",
    "loggamma_regimes_study": "record of the study; derive_freeze.py reads it to rebuild the "
                              "freeze record of #12/#15, a record of its own date",
}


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


def main_scope():
    """The evidence sets the main exporter fills, as ci/ExcelGridExport.psm1 lists them."""
    with open(PSM1, encoding="utf-8", errors="replace") as f:
        text = f.read()
    m = re.search(r"ScopeValue\s+=\s+@\((.+?)\)", text, re.S)
    return set(re.findall(r'"([^"]+)"', m.group(1))) if m else {"main grid"}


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
    scope = main_scope()
    counts = main_grid_counts()
    out = ["# Observation sets that no dispatch exports (#499)", "",
           "Generated by `inventory.py` from the repository; do not edit. The observations of a",
           "study grid listed here keep the value of the source they were last exported from;",
           "the last column says why that is accepted. The main-grid rows of the first four sets",
           "are filled by the main exporter (`export_main`) since #499.", "",
           "| Set | Study grid | Rows | Rows in `probability_accuracy_grid.csv` | Observations last changed | "
           "Macro | Main-grid rows exported | Study grid |",
           "| --- | --- | ---: | ---: | --- | --- | --- | --- |"]
    for name, folder, grids, module, macro, main_set in SETS:
        grid_text = ", ".join(f"`{g}`" for g in grids) or "none (rows live only in the main grid)"
        grid_rows = sum(rows(os.path.join(BENCH, folder, g)) for g in grids)
        copies = counts.get(main_set, 0) if main_set else 0
        if grids:
            changed = max((last_export(f"benchmark/{folder}/{g}") for g in grids),
                          key=lambda v: v.split()[-1])
        elif main_set in scope:
            changed = "with every main export"
        else:
            changed = last_export("benchmark/probability_accuracy_grid.csv", main_set)
        flag = "yes" if macro_exists(folder, module, macro) else "MISSING"
        exported = ("`export_main`" if main_set and main_set in scope
                    else ("-" if not main_set else "**no**"))
        study = f"`{name}` export" if name in names else f"kept: {RETIRED.get(name, '**no reason**')}"
        out.append(f"| `{name}` | {grid_text} | {grid_rows or '-'} | {copies or '-'} | {changed} "
                   f"| `{macro}` ({flag}) | {exported} | {study} |")
    main_only = {k: v for k, v in counts.items() if k != "main grid"}
    filled = sum(v for k, v in counts.items() if k in scope)
    out += ["", f"The main exporter fills {filled} of the {sum(counts.values())} rows of "
                f"`probability_accuracy_grid.csv`: those of `main grid` "
                f"({counts.get('main grid', 0)}) and of "
                + ", ".join(f"`{k}` ({v})" for k, v in sorted(main_only.items()) if k in scope)
                + ". The rows of the first three are copies of rows of their study grids; "
                "the references of a copy come from its study grid (sync_study_copies.py), "
                "its observation from the main exporter.",
           "", f"Main-grid rows of these sets that no dispatch refreshes: "
               f"{sum(counts.get(m, 0) for *_, m in SETS if m and m not in scope)}.", ""]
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
