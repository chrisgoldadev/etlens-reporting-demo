# S19-missing-plant-week

Plant B is missing only the latest 2026-12-14 row while the other plants remain.

## Expected result

- Status: **INVALID**
- Error codes: MISSING_PLANT_WEEK
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
