# S28-inactive-offset-operations

plant-a.xlsx stores the Operations table on an inactive worksheet beginning at B3 rather than A1.

## Expected result

- Status: **VALID**
- Error codes: none
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.

The first workbook's `Operations` table is on an inactive worksheet and begins at B3. Discovery must search all worksheets and honor the table reference rather than assuming A1.
