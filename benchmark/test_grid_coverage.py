"""Fixtures for the main-grid coverage checker and the debt it honours."""
import copy

import check_grid_coverage as C

fails = []


def check(condition, message):
    if not condition:
        fails.append(message)


def row(function="F_InverseCumulative", regime="envelope_domain",
        arg1="0.9", arg2="1000000", evidence_set="main grid"):
    return {
        "function": function, "arg1": arg1, "arg2": arg2,
        "arg3": "3", "arg4": "", "regime": regime,
        "evidence_set": evidence_set,
    }


def contract(function="F_InverseCumulative", regime="envelope_domain"):
    return {"contract_id": function + "." + regime,
            "function": function, "regime": regime, "status": "active"}


def debt_for(result):
    """An entry as _evidence_debt.accepted returns it (its rules: test_evidence_debt.py)."""
    return [{"id": "DEBT-1", "rows": copy.deepcopy(result["missing_identity_objects"])}]


# 1. clean strict grid: every main row is claimed; non-main study rows are ignored
clean = C.evaluate_coverage([row(), row(evidence_set="study")], [contract()], [])
check(C.validate_strict(clean) == [], "clean strict grid passes")
check(clean["main_rows"] == 1 and clean["claimed_rows"] == 1,
      "non-main study row excluded")

# 2. lost contract is a strict missing disposition
lost = C.evaluate_coverage([row()], [], [])
check(any("no contract or exemption" in x for x in C.validate_strict(lost)),
      "lost contract fails strict mode")

# 3. a complete named explicit exemption is a final disposition
ident = C.row_identity(row())
exemption = {
    "exemption_id": "EX-1", "identity": ident, "reason": "structural invariant",
    "owner": "danielep71", "review_policy": "review at every release", "status": "active",
}
exempt = C.evaluate_coverage([row()], [], [exemption])
check(C.validate_strict(exempt) == [] and exempt["exempt_rows"] == 1,
      "explicit exemption passes strict mode")

# 4. stale exemptions and unknown statuses fail
stale = C.evaluate_coverage([row()], [contract()], [exemption])
check(any("stale exemption" in x for x in C.validate_strict(stale)),
      "stale exemption fails")
bad_status = copy.deepcopy(exemption); bad_status["status"] = "temporary"
bad = C.evaluate_coverage([row()], [], [bad_status])
check(any("unknown status" in x for x in C.validate_strict(bad)),
      "unknown exemption status fails")

# 5. registered debt passes, and is still counted and named as missing
baseline = C.evaluate_coverage([row()], [], [])
debt = debt_for(baseline)
check(C.validate(baseline, debt, []) == [], "a registered gap is accepted")
check("KNOWN COVERAGE DEBT" in C.summary_markdown(baseline, [])
      and "COMPLETE" not in C.summary_markdown(baseline, []),
      "a registered gap is reported as debt, not as complete")
check(any("no contract or exemption" in x for x in C.validate(baseline, [], [])),
      "an unregistered gap fails")

# 6. the registry rules come first: a refused registry covers nothing
refused = C.validate(baseline, [], ["debt DEBT-1 expired"])
check("debt DEBT-1 expired" in refused and len(refused) == 2,
      "refused debt fails with its reason and with the gap it no longer covers")

# 7. debt covers its exact rows: new, changed-argument and changed-regime rows fail
for label, rows in {
    "new row": [row(), row(arg1="0.8")],
    "changed argument": [row(arg2="1000001")],
    "changed regime": [row(regime="all")],
}.items():
    grown = C.evaluate_coverage(rows, [], [])
    check(any("registered debt" in x for x in C.validate(grown, debt, [])),
          f"{label} is outside the debt")

# 8. a registered row that is settled or deleted makes its entry stale
for label, now in {
    "claimed row": C.evaluate_coverage([row()], [contract()], []),
    "deleted row": C.evaluate_coverage([], [], []),
}.items():
    check(any("no longer a gap" in x for x in C.validate(now, debt, [])),
          f"{label} leaves a stale entry")

# 9. rows the shared identity (#90) cannot place fail closed, never as a
# private identity: non-finite or unparsable arguments, a blank regime (no
# longer read as 'all') and key fields with surrounding whitespace
refusals = {
    "non-finite argument": row(arg1="inf"),
    "unparsable argument": row(arg1="1.#INF"),
    "blank regime": row(regime=""),
    "blank function": row(function=""),
    "untrimmed function": row(function=" F_InverseCumulative"),
    "untrimmed regime": row(regime="envelope_domain "),
    "untrimmed evidence_set": row(evidence_set="main grid "),
}
for label, bad_row in refusals.items():
    refused = C.evaluate_coverage([bad_row], [contract(), contract(regime="all")], [])
    check(refused["main_rows"] == 0 and len(refused["errors"]) == 1
          and C.validate_strict(refused) == refused["errors"],
          f"{label} is a blocking error ({refused['errors']})")
check(C.identity_key(C.row_identity(row(arg1="inf")))[1] == "?inf",
      "a non-finite argument keys to the marked double_key, as in every grid tool")
missing_column = {k: v for k, v in row().items() if k != "regime"}
check(any("no 'regime' column" in x
          for x in C.evaluate_coverage([missing_column], [contract()], [])["errors"]),
      "a row without a regime column fails closed")
zeros = C.evaluate_coverage([row(arg1="-0"), row(arg1="0")], [], [])
check(zeros["missing_rows"] == 2 and len(zeros["missing_identities"]) == 2,
      "-0 and +0 are two identities")

if fails:
    print("FAIL: main-grid coverage fixtures")
    for failure in fails:
        print("  - " + failure)
    raise SystemExit(1)
print("PASS: main-grid coverage checker (strict, exemption, registered debt, "
      "new/changed/settled/deleted rows, non-main row, shared-identity "
      "refusals and signed zeros)")
