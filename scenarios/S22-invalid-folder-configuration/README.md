# S22-invalid-folder-configuration

The configured source directory is deliberately absent; no workbook is generated.

## Expected result

- Status: **INVALID**
- Error codes: INVALID_FOLDER_CONFIGURATION
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.

This scenario intentionally has no `data/` folder. The expected input path is `configured-folder-does-not-exist`, which must fail closed as an invalid configuration.
