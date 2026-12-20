# S11-missing-internal-week

All three rows for 2026-12-07 are removed while earlier and later weeks remain.

## Expected result

- Status: **INVALID**
- Error codes: MISSING_INTERNAL_WEEK
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
