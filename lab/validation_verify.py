"""Cross-check the Lab snapshot against the repository's existing assurance gate.

This is a projection check, not an independent evaluator or a new numerical
certification. Run with full Git history, as render_readme_assurance requires.
"""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
import sys


ROOT = Path(__file__).resolve().parents[1]
INPUTS = (
    "benchmark/excel_regression_record.json",
    "benchmark/observation_manifest.json",
    "benchmark/holdout/holdout_manifest.json",
    "benchmark/accuracy_summary.md",
    "benchmark/holdout/holdout_summary.md",
    "benchmark/accuracy_contracts.csv",
    "benchmark/accuracy_guarantees.csv",
    "benchmark/numerical_limitations.csv",
    "benchmark/release_readiness.json",
    "docs/PUBLIC_API.txt",
    "VERSION",
)


def require(ok: bool, message: str) -> None:
    if not ok:
        raise ValueError(message)


def verify() -> None:
    sys.path.insert(0, str(ROOT / "benchmark"))
    from render_readme_assurance import build_model

    text = (ROOT / "lab/validation-data.js").read_text(encoding="utf-8")
    prefix = "const ProbabilityLabValidationData = "
    suffix = ";\nif (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabValidationData;\n"
    require(text.count(prefix) == 1 and text.endswith(suffix), "Invalid Lab snapshot wrapper")
    snap = json.loads(text.split(prefix, 1)[1][:-len(suffix)])
    require(snap["schema"] == 1, "Unsupported Lab validation schema")
    require(set(snap["sourceBlobs"]) == set(INPUTS), "Snapshot input inventory differs")
    for rel in INPUTS:
        raw = (ROOT / rel).read_bytes().replace(b"\r\n", b"\n")
        blob = hashlib.sha1(
            b"blob " + str(len(raw)).encode("ascii") + b"\0" + raw,
            usedforsecurity=False,
        ).hexdigest()
        require(blob == snap["sourceBlobs"][rel], f"Stale Lab snapshot input: {rel}")

    model = build_model(str(ROOT))
    require(not model["stale"], "Repository assurance model reports stale evidence")
    excel = model["excel"]
    main = model["binding"]
    hold = model["holdout"]
    actual = {
        "regression": "carried" if excel["carried"] else "exact",
        "main": "carried" if main["carried"] else "exact",
        "holdout": "carried" if hold["carried"] else "exact",
    }
    require(snap["binding"] == actual, "Lab binding state differs from official model")
    require(snap["api"] == model["api"], "API counts differ")
    record = json.loads((ROOT / INPUTS[0]).read_text(encoding="utf-8"))
    regression = snap["regression"]
    require(regression["candidate"] == record["candidate_sha"], "Candidate differs")
    require(regression["finishedAt"] == record["finished_at"], "Run date differs")
    require(regression["runId"] == record["runner"]["workflow"]["run_id"], "Run ID differs")
    require(regression["passed"] == excel["passed"] and regression["assertions"] == excel["assertions"], "Regression counts differ")
    require(all(s["status"] == "PASS" for s in regression["stages"]) == excel["green"], "Regression state differs")
    require(snap["main"]["coverage"] == model["coverage"], "Coverage differs")
    require(snap["main"]["verdicts"] == model["verdicts"], "Contract verdicts differ")
    require(snap["main"]["targetMissed"] == model["target_missed"], "Target-miss tally differs")
    require(snap["main"]["manifest"]["commit"] == main["commit"], "Main manifest commit differs")
    require(snap["main"]["manifest"]["retainedExport"] == excel["grids"]["benchmark/probability_accuracy_grid.csv"], "Main export certification differs")
    require(snap["holdout"]["manifest"]["retainedExport"] == excel["grids"]["benchmark/holdout/holdout_grid.csv"], "Holdout export certification differs")
    require(snap["holdout"]["observations"] == hold["observations"], "Holdout observations differ")
    require(snap["holdout"]["contracts"] == hold["contracts"], "Holdout coverage differs")
    for key, name in (("PASS", "pass"), ("FAIL", "fail"), ("INCOMPLETE", "incomplete")):
        require(snap["holdout"]["verdicts"][key] == hold[name], f"Holdout {key} tally differs")
    require({row["id"] for row in snap["contracts"]} == model["contracts"]["ids"], "Contract registry differs")
    require(snap["release"]["recordedRelease"] == model["readiness"]["release"], "Readiness version differs")
    require(snap["release"]["certified"] == model["readiness"]["certified"], "Readiness verdict differs")
    require(snap["release"]["reviewed"] == model["readiness"]["reviewed"], "Readiness date differs")
    require([b["issue"] for b in snap["release"]["blockers"] if b["status"] == "open"] == [b["issue"] for b in model["open_blockers"]], "Open blockers differ")
    print("PASS: Lab validation snapshot agrees with the existing source-bound assurance model")


if __name__ == "__main__":
    try:
        verify()
    except (OSError, ValueError, KeyError, TypeError) as exc:
        sys.exit(f"FAIL: {exc}")
