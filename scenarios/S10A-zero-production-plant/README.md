# S10A-zero-production-plant

Plant A has zero production and zero scrap while the organization still has a positive production denominator.

## Expected result

- Status: **WARNING**
- Error codes: none
- Warning codes: ZERO_PRODUCTION
- Info codes: none

The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.
