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

The output path and source folder are mandatory. The script rejects every existing output or log path, output/log equality, source/repository collision and reparse-point alias before any write. It creates a private Excel COM instance, writes rectangular text-formatted `cfg_Settings` and `cfg_Plants` tables, adds M queries in manifest order, verifies `Workbook.Queries.Item(...).Formula` and `Value2` string types after save/reopen, attempts to load only `fact_Operations` through the `$Workbook$`/`Location=fact_Operations` Mashup candidate with `SELECT * FROM [fact_Operations]` and foreground refresh, writes a validated private evidence log, and releases only the COM objects it created. It never overwrites arbitrary files, writes a fallback log to an unvalidated path, closes another session, changes global Trust Center policy, or invokes process termination.

The Mashup OLE DB load call is intentionally marked **unverified** until a real operator run confirms it for the installed Office build. Exit code `3` means the workbook and queries were prepared but the load call was not verified; follow the manual fallback below. Exit code `1` means preparation failed. Exit code `0` only means the COM call completed without an exception; it is not native acceptance.

## Manual fallback in Excel UI

Use this path when the COM load is unavailable or produces an Office-version-specific dialog:

1. Open a new blank workbook in Excel Desktop and save it to the explicit output path.
2. On `Settings`, create an Excel Table named `cfg_Settings` with columns `Setting`, `Value`; format both columns as **Text** before entering the source folder and values `1`, `0.03`, `UTC`.
3. On `PlantConfig`, format both columns as **Text**, then create `cfg_Plants` with rows `A/plant-a.xlsx`, `B/plant-b.xlsx`, and `C/plant-c.xlsx`.
4. Open the existing queries in the prepared workbook. If the preparation utility could not add them, create only the missing queries from `power-query/` in the order listed by `power-query/manifest.json`; do not create duplicates or alter query names.
5. Keep all queries connection-only except `fact_Operations`. Load `fact_Operations` to a table on a `Snapshot` sheet. Do not create a separate independent load for facts or status.
6. Leave Excel privacy levels and Trust Center defaults unchanged. Refresh once and confirm that `src_SourceFolder` evaluates without a Formula.Firewall error before continuing.
7. Disable background refresh where supported. Run `Refresh All` in the foreground and wait for completion.
8. Check the `STATUS` row, `SnapshotId`, `EvaluationTimestampUtc`, counts, week range, and diagnostic count. Check that `INVALID` has no `FACT` or `AGGREGATE` rows.

Use the versioned [D3a scenario matrix](../../tests/d3a_scenario_matrix.json) for the expected status, diagnostic codes, fact count, aggregate count, and native test condition for all 30 scenarios. Configuration mutations are separate in [d3a_configuration_cases.json](../../tests/d3a_configuration_cases.json); the main harness runs all six in isolated workbook copies, records each result, and they must produce controlled `INVALID` diagnostics. They are not folded into the 30-case D2 oracle. S27 is routed to its dedicated native script below rather than duplicated in the product matrix run.

For the automated Windows run, execute `scripts/run_d3a_native_validation.ps1` with a prepared workbook and a new output directory outside the checkout. The harness uses one open workbook and one physical load for baseline → update → invalid → recovery, requires a new `SnapshotId`/timestamp on every refresh, then runs matrix cases in isolated copies. It checks query formulas, the single physical load, status/severity/counts, actual KPI columns with numeric tolerance, null versus zero, all fact keys/values/lineage, Excel serial dates (including Date1904), and writes uniform CSV/JSON evidence. Relocation and repeated refresh are executable additional cases. Use `-ScenarioName S22-invalid-folder-configuration` (or another failed case) for a selective matrix retest; this skips the long sequence, six configuration mutations and additional refreshes. Controlled interruption/recovery and S27 native discovery have explicit operator steps and remain `NOT RUN` until the operator records evidence; a missing mandatory result forces overall `NOT RUN`.

Repository/input preflight and each required sequence case are recorded even when they fail. A safe preflight failure is written as `d3a-native-preflight-error.json`; refresh failures write a case-specific error alongside the evidence. Never treat missing evidence as acceptance.

Run `scripts/run_d3a_s27_native.ps1` separately for the isolated S27 native M gate. It creates a disposable workbook containing only the configuration, shared production discovery function and synthetic collision query; it does not add a product fact load. The result must show `AMBIGUOUS_EXPECTED_FILE` and no `MISSING_EXPECTED_FILE`. The main matrix harness records S27 as a dedicated NOT RUN/manual gate and does not claim that its product matrix copy owns this result.

Run the COM-free validator tests with `scripts/test_d3a_native_validation.ps1`. They mutate attainment, scrap-rate nulls, snapshot identity, dates, scenario lookup, diagnostic codes and counts; each mutation must be rejected. This Linux environment has no PowerShell/Excel COM, so those tests are reported `NOT RUN` here rather than being represented as PASS.

Saved snapshot evidence can be revalidated without Excel Desktop:

```powershell
pwsh .\scripts\validate_d3a_snapshot.ps1 `
  -SnapshotPath "C:\ETLens\evidence\native-date-validation\D3a-native-...\matrix\01-S01-baseline\snapshot-S01-baseline.json" `
  -ScenarioName "S01-baseline" `
  -OutputPath "C:\ETLens\evidence\snapshot-revalidation.json"
```

Use the same command with `S22-invalid-folder-configuration` or another failed scenario for a targeted saved-evidence check. The tool uses the independent matrix/oracle and reports `NativeExcel = NOT RUN`; it never opens Excel or changes evidence.

JSON snapshots are read through `ConvertFrom-JsonPreservingDates`. PowerShell 7.5 or later uses `ConvertFrom-Json -DateKind String`, preserving the original UTC timestamp text. Windows PowerShell 5.1 uses `System.Web.Extensions`/`JavaScriptSerializer` as a compatibility fallback. Other versions without either capability fail closed with an upgrade instruction; they do not accept an automatically converted `DateTime` as evidence. CSV snapshots continue to use `Import-Csv`, so the JSON and CSV regression case must produce identical snapshot identity and validation results.

For S22, the harness points `SourceFolder` at an intentionally unavailable path and captures any pre-existing table identity before refresh. A returned snapshot with the same identity is rejected as stale rather than accepted as the S22 result; a fresh `INVALID_FOLDER_CONFIGURATION` snapshot must be observed.

## Final D3 acceptance scope

ETLens Reporting Demo is a public portfolio demonstration, not an enterprise production solution. The accepted D3 demonstration scope covers the baseline, weekly update, invalid-data fail-closed behavior and recovery, zero-denominator KPI handling, source relocation and repeated refresh. Existing evidence and scenario definitions remain versioned.

The historical S22 result remains **FAIL** because an unavailable source did not prove publication of a fresh `INVALID` snapshot; this limitation is accepted and is not relabeled as PASS. S27 and controlled interruption/recovery are deferred outside the mandatory D3 acceptance criteria. The Excel 1904 limitation remains documented, and every other unexecuted native gate retains its actual **NOT RUN** status.

The only remaining operator action is the six existing configuration mutations. Use the current technical workbook and `-ConfigurationOnly`; do not run S22, S27, the warning scenarios or the full matrix again:

```powershell
pwsh .\scripts\run_d3a_native_validation.ps1 `
  -WorkbookTemplate "C:\Users\KRZYGOLD\AppData\Local\Temp\etlens-d3-final-20261221T192418\ETLens_D3a_Technical.xlsx" `
  -RepositoryRoot (Get-Location).Path `
  -OutputDirectory "C:\Users\KRZYGOLD\AppData\Local\Temp\etlens-d3-final-20261221T192418\configuration-only-final" `
  -ConfigurationOnly
```

Keep the output directory outside the checkout and use a new directory for each run. The expected result is six controlled `INVALID` configuration cases with zero FACT/AGGREGATE rows. This final retest does not change the accepted historical S22, S27 or NOT RUN records.

## D4 dashboard handoff requirements

D4 must use the snapshot contract without changing the D3 engine:

- **Last successful refresh** must display the timestamp stored for the latest successful snapshot, never the current system time.
- The dashboard must show the status of the latest available snapshot clearly.
- It must provide a short instruction for a failed refresh, such as checking the source folder and rerunning the refresh after correcting the input.
- A previously stored `VALID` status must never be presented as proof that data is current after a failed refresh.

These are D4 requirements only; no dashboard implementation is included in D3.

## Updating an existing technical workbook

To update an already prepared workbook without rebuilding it, make a private copy, open Power Query Editor, open the existing `cfg_Plants` query, and replace only its Advanced Editor formula with the current contents of `power-query/cfg_Plants.m`. Keep the query name, connection-only state and workbook load plan unchanged; do not recreate the workbook or other queries. Save, reopen and run Refresh All. Confirm that the fixed A/B/C roster remains valid and that the duplicate-plant-key mutation returns `DUPLICATE_PLANT_CONFIGURATION` before running the short operator gate.

## Native date representation gate

The provider may return an Excel `WeekStart` cell as a numeric serial when `Excel.Workbook(fileBinary, null, true)` is used. The versioned [date representation cases](../../tests/d3a_date_representation_cases.json) are an operator evidence matrix, not a Python or static substitute for native M execution. Use private copies outside the checkout and record one evidence file per case:

1. Prepare a workbook with the existing builder and a copied three-file source folder. Do not edit the M source or the repository fixtures.
2. For each case, change only the copied `Operations[WeekStart]` cell in Excel Desktop: baseline serial `46349`, native date, midnight datetime, non-midnight datetime, fractional serial, numeric text, invalid text, blank, non-Monday serial, serial `60`, and an out-of-range serial. Save the source copy.
3. Set the prepared workbook's editable `cfg_Settings.SourceFolder` to that copied folder, leave privacy/trust settings unchanged, run `Refresh All`, and record the `STATUS`, `DIAGNOSTIC` code/message, and whether `FACT`/`AGGREGATE` rows were suppressed.
4. Run the existing native harness for the baseline and retain its evidence outside Git:

   ```powershell
   .\scripts\run_d3a_native_validation.ps1 `
     -WorkbookTemplate "C:\ETLens\evidence\ETLens_D3a_Technical.xlsx" `
     -OutputDirectory "C:\ETLens\evidence\native-date-validation"
   ```

5. To investigate a 1904 source, work on a copied source workbook and record its actual date system. Do not use the report workbook's `Date1904` property as a proxy. Numeric 1904 serials are outside the supported numeric contract because the provider does not expose source epoch metadata; use typed dates or record the case as unsupported/NOT RUN rather than applying a silent 1462-day shift. The 1904 matrix row is explicitly an unsupported input-contract case, not an executable diagnostic assertion: the production reader cannot detect or automatically reject it. This remains an unresolved release-readiness limitation.

The expected native outcomes are: `46349 -> 2026-11-23`; midnight datetime PASS; non-midnight/fractional values `DATE_HAS_TIME`; numeric or invalid text `INVALID_TYPE`; blank `NULL_VALUE`; non-Monday `NON_MONDAY_DATE`; reserved/out-of-range serials `INVALID_TYPE`. Any mismatch, Formula.Firewall error, privacy prompt, stale snapshot or unexpected FACT publication is a FAIL/NOT RUN and must not be bypassed by changing global privacy settings.

The first D3c gate is `scripts/preflight_d3a_windows.ps1`. It verifies Windows/PowerShell/path identity, repository SHA and M-source hashes without instantiating Excel COM or changing the repository. Only after this preflight reports PASS should the operator run the builder, native matrix and manual interruption gates.

### SHA-256 evidence interpretation

`MSourceSHA256` in operator evidence is the byte hash of the repository `.m` source files captured by preflight. It is not a hash of the workbook binary or an Excel COM `Query.Formula` string. Excel may normalize CRLF to LF and omit a terminal newline during formula round-trip, so a report containing embedded-formula lengths or normalized comparison status can differ from a source-file SHA without indicating source drift. Compare the repository SHA, source-file path and formula comparison status together; treat a same-file SHA mismatch as drift, but do not infer drift from Excel's normalized formula text alone.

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
