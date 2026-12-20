# S26-mixed-case-filenames

Expected source filenames use mixed casing and must still resolve case-insensitively.

## Expected result

- Status: **VALID**
- Error codes: none
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
