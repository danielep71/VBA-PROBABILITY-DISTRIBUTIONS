# Observation sets that no dispatch exports (#499)

`INVENTORY.md` lists, from the repository, every committed Excel observation
set the Excel VBA Regression workflow cannot export, with the commit and date
of its last change to the observed cells. `inventory.py --check` (in the
evidence suite) fails when it is stale.

| File | Role |
| --- | --- |
| `inventory.py` | derives the list; `--check` compares it with `INVENTORY.md` |
| `INVENTORY.md` | the list: set, study grid, rows, main-grid copies, last export, macro, dispatch name |
