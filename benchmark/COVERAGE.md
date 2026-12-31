# Main-grid row disposition

`check_grid_coverage.py` prevents a measured main-grid row from being silently
ignored because no accuracy contract matches its function and regime.

The canonical row identity is the function, four argument values as IEEE-754
binary64 bit patterns, regime, and evidence set. Decimal spellings therefore do
not create false drift, while a one-ulp argument change remains distinct.

## Disposition

Every main-grid row must match an active or characterization contract, or an
explicit final entry in `accuracy_row_exemptions.json`. Missing, stale,
duplicate, conflicting, or malformed dispositions fail. The only other way a row
can stay is registered debt, below.

The transition mode of issue #22, which permitted the unresolved subset of the
frozen 36-row baseline from `bde92dd7037e4fde05e620745a1c54b0cbc3a261`, is gone
from the tool since #193. While it was there, one command could register any new
gap as v1.0.0 debt.

## Evidence debt

`evidence_debt.json` registers a row that a gate would refuse and that is allowed
to stay until a release (#193). There are two kinds:

| Kind | Row | Gates that honour it |
| --- | --- | --- |
| `coverage` | A main-grid row without a contract or exemption | `check_grid_coverage.py`, `compute_errors.py`, `render_readme_assurance.py` |
| `survival_reference` | A survival reference below the 25-digit floor | `check_survival_references.py` |

**Inventory on 2026-12-31:** no debt of either kind. All 1,863 main-grid rows are
claimed, no exemption is registered, and every survival reference meets the
floor. The registry is empty. `GENERATOR_GRID_RECONCILIATION.md` lists 340
main-grid rows whose generator is not known. They are not debt: each has a
contract and an observation. Issue #32 (v1.2.0) owns them.

An entry holds `id`, `kind`, `owner`, `issue`, `reason`, `expiry` (a release
`vX.Y.Z`), `grid`, `source` and the exact `rows`. `source` records the digests of
the grid and of the production modules the gap was found with, and a commit that
is already on the release branch, such as the last release: a commit of the pull
request disappears when it is squashed.

`check_evidence_debt.py` applies the rules, and a gate that meets one broken rule
honours no entry at all:

- **Release context.** The last release is the highest `vX.Y.Z` tag in the history
  of `HEAD`. A release is being prepared while `VERSION` is above it. The branch
  name is never read. No tag, a shallow clone or a `VERSION` below the tag fails.
- **Expiry.** An entry expires with a release that can directly follow the last
  one: the next patch, minor or major. It fails as soon as `VERSION` or a tag
  reaches that release.
- **No release ships debt.** While a release is prepared, every entry fails,
  whatever its expiry. A row that a release was tagged with all the same keeps
  failing after the tag, until it is settled.
- **No extension.** Every committed version of the registry is read. A row keeps
  the earliest expiry it was ever given, so editing it, renaming the entry, or
  retiring and adding it again changes nothing.
- **No growth.** An entry only loses rows. Another gap needs an entry of its own.
- **No debt for a new function.** The last release must hold the function.
- **Nothing old returns.** The rows of the two registries before #193, settled
  with v1.0.0, cannot be registered again.

A pull request could still edit the checker itself. The review of the change is
what protects it.

### Register debt

Settle the gap if you can: add the contract or correct the reference. Otherwise:

1. Open an issue that owns the debt, in the milestone of its expiry.
2. For a coverage gap, print the entry and paste it into the registry. For a
   survival reference, write the entry with the grid, function, arguments and
   reference that `check_survival_references.py` reports.

   ```
   python check_evidence_debt.py --draft DEBT-1 --owner NAME --issue N --expiry vX.Y.Z --reason "why it cannot be settled now"
   ```

3. Add the blocker of the issue to `release_readiness.json` (coverage only) and
   run `python refresh_evidence.py`. The summaries then show the debt.

### Retire debt

Settle the rows and delete them from the entry in the same pull request; delete
the entry with its last row. A settled or removed row that is still registered
fails the gate. `rebase_survival_debt.py --write` does both for survival
references.

## How the 36 baseline rows were resolved

| Rows | Disposition |
| ---: | --- |
| 9 | Student-t inverse, `envelope_domain`: claimed by the 5E-15 contract of #34 |
| 9 | Chi-square inverse, `envelope_domain`: claimed by `ChiSquare_InverseCumulative.envelope_domain.quantile_rel` |
| 18 | F inverse, `envelope_domain`: claimed by `F_InverseCumulative.envelope_domain.quantile_rel` |

The two new contracts carry the inverse guarantee of the accuracy policy,
1E-12, as their threshold: a policy floor, not a value fitted to the rows.
The measured worst is 1.09E-15 for Chi-square and 2.15E-15 for F.

With the same change, in the main grid: three `validated` F rows that
duplicated `envelope_domain` rows at (1E6, 3) were removed; five `validated`
F rows with a degree of freedom of 1E6 moved to `envelope_domain`, where
their domain says they belong; and the eight Student-t rows at p = 0.5 moved
to `exact_median`, scored by absolute error against a threshold of zero and
held by exact-zero assertions of the Excel regression. In the consolidated
holdout, eight F rows at (1.5, 2E5) and (5E5, 4) moved to `envelope_domain`.

`coverage_summary.md` is generated from the current grid and registry. The
current remaining-debt count is never copied from the frozen baseline metadata.
