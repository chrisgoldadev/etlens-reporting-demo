# S15-corrupt-expected-xlsx

plant-a.xlsx is intentionally not a ZIP/XLSX file; this is the documented corrupt-fixture exception.

## Expected result

- Status: **INVALID**
- Error codes: CORRUPT_EXPECTED_WORKBOOK
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.

The corrupt `plant-a.xlsx` bytes are intentional and are the only non-XLSX fixture in D2; they exercise the expected-workbook corruption diagnostic.
