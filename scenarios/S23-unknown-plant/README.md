# S23-unknown-plant

plant-a.xlsx contains plant D, which is outside the configured A/B/C roster.

## Expected result

- Status: **INVALID**
- Error codes: UNKNOWN_PLANT
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
