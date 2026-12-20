# S20-null-value

plant-a.xlsx contains a null ProducedUnits cell.

## Expected result

- Status: **INVALID**
- Error codes: NULL_VALUE
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
