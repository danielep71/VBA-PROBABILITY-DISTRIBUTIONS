"""Test helper: register the open main-grid rows of a historical snapshot (#193).

test_refresh_evidence.py and test_render_readme_assurance.py run the current tools
on commit 8fd0af5, which predates the evidence-debt registry and has the open rows
of #22. This registers them as they were owed: before a first release, to v1.0.0.
"""
import os
import subprocess
from pathlib import Path

import _evidence_debt
from check_grid_coverage import evaluate_paths


def register_open_rows(root):
    subprocess.run(["git", "-C", root, "tag", "v0.0.0"], check=True, capture_output=True)
    commit = subprocess.run(["git", "-C", root, "rev-parse", "HEAD"], check=True,
                            capture_output=True, text=True).stdout.strip()
    bench = os.path.join(root, "benchmark")
    result = evaluate_paths(*(os.path.join(bench, name) for name in (
        _evidence_debt.MAIN_GRID, "accuracy_contracts.csv", "accuracy_row_exemptions.json")))
    digest = "sha256:" + "0" * 64
    _evidence_debt.dump(Path(root), [{
        "id": "snapshot", "kind": "coverage", "owner": "danielep71", "issue": 22,
        "reason": "open rows of the snapshot", "expiry": "v1.0.0",
        "grid": _evidence_debt.MAIN_GRID,
        "source": {"commit_sha": commit, "grid_sha256": digest,
                   "production_modules": {"snapshot": digest}},
        "rows": result["missing_identity_objects"]}])
