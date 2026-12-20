# S02-update

The baseline with one appended 2026-12-21 row in each existing source table.

## Expected result

- Status: **VALID**
- Error codes: none
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.

To reproduce the update manually, copy the baseline workbooks, append the single 2026-12-21 record for A, B, and C to each existing `Operations` table, and restore by replacing the temporary files with the untouched baseline.
