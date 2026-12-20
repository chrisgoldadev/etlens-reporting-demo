# D3a Windows operator preparation guide

Status: **Preparation only.** This guide and the PowerShell utility are not a native Excel validation result. The D3a Cloud environment is Linux and cannot execute Microsoft 365 Excel Desktop.

## Prerequisites

- Windows 10/11 with Microsoft 365 Excel Desktop and Power Query available.
- A clean checkout of this repository at the approved D3a branch SHA.
- A local copy of the D2 baseline or an approved scenario source folder.
- Permission to create a technical workbook in a dedicated output directory.
- Excel privacy/trust settings reviewed through normal organization policy. Never disable security globally.

## Preferred preparation path

From PowerShell in the repository root:

```powershell
.\scripts\build_technical_workbook.ps1 `
  -OutputPath "C:\ETLens\evidence\ETLens_D3a_Technical.xlsx" `
  -SourceFolder "C:\ETLens\sources" `
  -Verbose
```

The output path and source folder are mandatory. The script refuses to overwrite an existing workbook unless `-Force` is explicit and the destination has passed the protected-path checks. It rejects source/repository collisions and reparse-point aliases before writing, creates a private Excel COM instance, writes rectangular `cfg_Settings` and `cfg_Plants` tables, adds M queries in manifest order, verifies `Workbook.Queries.Item(...).Formula` equals each M source after save/reopen, attempts to load only `fact_Operations` through the `$Workbook$`/`Location=fact_Operations` Mashup candidate, writes a validated private evidence log, and releases only the COM objects it created. It never writes a fallback log to an unvalidated path, closes another session, changes global Trust Center policy, or invokes process termination.

The Mashup OLE DB load call is intentionally marked **unverified** until a real operator run confirms it for the installed Office build. Exit code `3` means the workbook and queries were prepared but the load call was not verified; follow the manual fallback below. Exit code `1` means preparation failed. Exit code `0` only means the COM call completed without an exception; it is not native acceptance.

## Manual fallback in Excel UI

Use this path when the COM load is unavailable or produces an Office-version-specific dialog:

1. Open a new blank workbook in Excel Desktop and save it to the explicit output path.
2. On `Settings`, create an Excel Table named `cfg_Settings` with columns `Setting`, `Value`; enter the source folder and defaults `1`, `0.03`, `UTC`.
3. On `PlantConfig`, create `cfg_Plants` with rows `A/plant-a.xlsx`, `B/plant-b.xlsx`, and `C/plant-c.xlsx`.
4. Open the existing queries in the prepared workbook. If the preparation utility could not add them, create only the missing queries from `power-query/` in the order listed by `power-query/manifest.json`; do not create duplicates or alter query names.
5. Keep all queries connection-only except `fact_Operations`. Load `fact_Operations` to a table on a `Snapshot` sheet. Do not create a separate independent load for facts or status.
6. Disable background refresh where supported. Run `Refresh All` in the foreground and wait for completion.
7. Check the `STATUS` row, `SnapshotId`, `EvaluationTimestampUtc`, counts, week range, and diagnostic count. Check that `INVALID` has no `FACT` or `AGGREGATE` rows.

Use the versioned [D3a scenario matrix](../../tests/d3a_scenario_matrix.json) for the expected status, diagnostic codes, fact count, aggregate count, and native test condition for all 30 scenarios. Configuration mutations are separate in [d3a_configuration_cases.json](../../tests/d3a_configuration_cases.json); they must produce controlled `INVALID` diagnostics and are not folded into the 30-case D2 oracle.

For the automated Windows run, execute `scripts/run_d3a_native_validation.ps1` with a prepared workbook and a new output directory outside the checkout. The harness copies every scenario, refreshes the actual loaded snapshot, compares status/severity/counts/KPIs to the matrix and independent oracle, and writes `d3a-native-validation.csv` and `d3a-native-validation.json`. It includes the documented baseline/update/invalid/recovery sequence and separate relocation, repeated-refresh, interruption/recovery and S27 discovery cases. It reports `NOT RUN` for unavailable Excel COM or cache/cancellation behavior; it never manufactures PASS from a successful COM call.

## Native evidence package

The operator should keep evidence outside Git and outside public repository paths. Record:

- Excel version/build and Windows version;
- repository SHA and SHA-256 for every M source file;
- source folder scenario and expected status;
- actual status row, timestamp, file/row/week counts, and diagnostics;
- whether `Workbook.Queries.Formula` exactly matches each M file;
- whether queries are connection-only or loaded as planned;
- Refresh All completion, cancellation, and recovery observations;
- anonymized logs without local paths, account names, or private identifiers.

Do not commit the technical workbook, local paths, operator logs, or screenshots. Do not claim AC-14 or product acceptance from this preparation package. D3c/D5 must run the native matrix, baseline → update → invalid → recovery sequence, relocation test, repeated refresh, and controlled interruption/recovery tests in a separate operator run.
