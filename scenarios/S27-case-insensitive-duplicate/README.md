# S27-case-insensitive-duplicate

A Windows-portable filename-list fixture representing two source names that normalize to the same expected filename.

## Expected result

- Status: **INVALID**
- Error codes: AMBIGUOUS_EXPECTED_FILE
- Warning codes: none
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.

This scenario is represented as a filename list instead of colliding files on disk. The test passes both names to the discovery normalizer so it remains runnable on Windows, where those paths cannot coexist.
