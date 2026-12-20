# S04-duplicate-business-key

plant-a.xlsx repeats the 2026-12-14/A business key.

## Expected result

- Status: **INVALID**
- Error codes: DUPLICATE_BUSINESS_KEY
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
