# S12-plant-filename-mismatch

plant-b.xlsx contains a known plant C row.

## Expected result

- Status: **INVALID**
- Error codes: PLANT_FILENAME_MISMATCH
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
