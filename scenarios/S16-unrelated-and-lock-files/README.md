# S16-unrelated-and-lock-files

Valid baseline plus an unrelated file, a lock file, and a subfolder file that must not be discovered.

## Expected result

- Status: **VALID**
- Error codes: none
- Warning codes: none
- Info codes: INFO_LOCK_FILE, INFO_SUBFOLDER_IGNORED, INFO_UNRELATED_FILE

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
