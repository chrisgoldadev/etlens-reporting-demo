# S08-scrap-greater-produced

plant-a.xlsx contains ScrapUnits greater than ProducedUnits.

## Expected result

- Status: **INVALID**
- Error codes: SCRAP_GREATER_THAN_PRODUCED
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
