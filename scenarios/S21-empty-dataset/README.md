# S21-empty-dataset

All expected Operations tables contain headers but no records.

## Expected result

- Status: **INVALID**
- Error codes: EMPTY_DATASET
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
