# D3a Power Query engine

Status: **D3a implementation package; native Excel execution is not run in this environment.**

D3a provides versioned Power Query M sources, a single tagged snapshot contract, static dependency checks, and a Windows operator preparation script. It does not contain a dashboard or a final public workbook.

## Dependency graph

```text
cfg_Settings  +  cfg_Plants
       |              |
       |      src_SourceFolder  (local workbook reads + Folder.Contents)
       |              |
       +-------> fn_DiscoverExpectedFiles -> stg_SourceFiles
                        |
                 fn_ReadOperations
                        |
                 stg_Operations
                        |
                  dq_Validation
                        |
                 fact_Operations  (only physical load)
                    /       \
      agg_WeeklyPerformance  rpt_RefreshStatus
```

The exact file and dependency order is in [power-query/manifest.json](../../power-query/manifest.json). Query names are intentionally aligned with the D1 architecture.

## Configuration

The technical workbook must contain these editable Excel Tables:

| Table | Columns | Default values |
| --- | --- | --- |
| `cfg_Settings` | `Setting` text, `Value` text | `SourceFolder` operator supplied; `TargetAttainment` `1`; `TargetScrap` `0.03`; `TimestampZone` `UTC` |
| `cfg_Plants` | `Plant` text, `FileName` text | `A/plant-a.xlsx`, `B/plant-b.xlsx`, `C/plant-c.xlsx` |

`SourceFolder` is supplied at operator time. No developer or machine-specific path is committed. Discovery is direct-level only through `Folder.Contents`; subfolders are not traversed. The plant roster is fixed to exactly `A/plant-a.xlsx`, `B/plant-b.xlsx`, and `C/plant-c.xlsx` (filename comparison is case-insensitive). `cfg_Plants` is checked against that roster and any missing, duplicate, malformed or unexpected row makes the evaluation `INVALID`; it is never deduplicated or silently replaced. `cfg_Settings` requires one text value for each of `SourceFolder`, `TargetAttainment`, `TargetScrap`, and `TimestampZone=UTC`; missing and duplicate keys are controlled configuration errors.

`src_SourceFolder` is the Formula Firewall source-access boundary. It has no Power Query query dependencies: it reads the two operator-owned tables locally with `Excel.CurrentWorkbook`, repeats only the configuration-usability gate needed before source access, and calls `Folder.Contents` only when that gate is valid. `stg_SourceFiles` consumes its returned direct contents and composes the already-versioned configuration diagnostics and discovery result. This keeps direct source access separate from downstream query composition without disabling privacy levels, Fast Combine or any Trust Center setting.

## Extraction and validation

`stg_SourceFiles` filters the direct children returned by `src_SourceFolder` by exact expected filename after case normalization. It preserves the actual filename as `SourceFile`, ignores `~$` locks and unrelated files without opening them, records informational diagnostics, and rejects missing or colliding expected names.

`fn_DiscoverExpectedFiles` is the shared case-normalizing/grouping function. Production passes the direct `Folder.Contents` table; the isolated native S27 query passes a synthetic table containing two case-colliding names. This proves `AMBIGUOUS_EXPECTED_FILE` without a secondary `MISSING_EXPECTED_FILE`. `fn_ReadOperations` calls `Excel.Workbook` and selects `Kind = "Table"` and `Item = "Operations"` across all workbook sheets. It works when the table is on an inactive worksheet, including the D2 `B3:F7` fixture, and does not use a worksheet name or an A1 assumption. The table's declared range supplies the rows. Required columns may be reordered; extras are logged as `INFO_EXTRA_COLUMNS`.

Raw values are validated before normalization:

- `WeekStart` must be a real Excel date or midnight datetime and a Monday.
- `Plant` must be text `A`, `B`, or `C` and match the expected filename mapping.
- Unit columns must be numeric, whole, non-negative, and non-null. No rounding conversion is performed before validation.
- `ScrapUnits` must not exceed `ProducedUnits`.

`Excel.Workbook(fileBinary, null, true)` is used so the native table supplies its column names and delayed type inference is available for validation. Required columns are selected before adding the internal row reference, so an extra `__RowReference` column cannot collide with lineage. Text is never passed through `Date.From`, `Number.From`, or rounding before its type has been accepted. Configuration numeric values use an explicit `en-US` culture; source numeric cells must already be numeric Excel values, so locale-formatted text is rejected as `INVALID_TYPE` rather than guessed. `try` wraps workbook enumeration, table evaluation and every scalar field; workbook/provider errors become `CORRUPT_EXPECTED_WORKBOOK` or a specific controlled diagnostic such as `UNREADABLE_OPERATIONS_TABLE`/`OUT_OF_RANGE`, not an uncaught query failure. Excel error cells are treated as invalid values and retained in diagnostics when the provider exposes them.

`WeekStart` accepts a native `date`, a midnight `datetime`, or a whole numeric Excel serial in the 1900 date system. Serial `46349` therefore normalizes to `2026-11-23`; serial `60` is rejected because it represents Excel's fictitious 1900 leap day. Fractional serials and non-midnight datetimes return `DATE_HAS_TIME`; non-Monday normalized dates return `NON_MONDAY_DATE`; nulls, numeric text, invalid text, non-finite values and out-of-range serials remain controlled `NULL_VALUE`/`INVALID_TYPE` diagnostics. Diagnostic messages identify the source column and observed type without echoing source values.

`Excel.Workbook` does not expose the source workbook's `Date1904` flag in the provider table, and the prepared report workbook's `Date1904` setting cannot describe each source workbook. The M contract therefore does not infer or silently shift numeric 1904 serials. Numeric serial inputs are supported only under the 1900 source date-system contract; operators must convert a 1904 source to typed dates or reject it before publication. The 1904 row in the date-representation matrix is an unsupported input-contract record, not an executable `UNSUPPORTED_SOURCE_DATE_SYSTEM` diagnostic assertion: the production reader cannot detect or automatically reject that source epoch. This is an unresolved release-readiness limitation and requires explicit operator evidence or a future date-system design before release.

The stable diagnostic codes mirror the D2 oracle. Errors retain source filename, plant, week and row reference where available. Unrelated paths are never included in public diagnostics.

## M syntax validation

The repository pins Microsoft's `@microsoft/powerquery-parser` at version `6.1.0` in `package-lock.json`. Run the actual parser locally with:

```bash
npm ci
npm run validate:m
```

The gate parses all 11 production `.m` files, checks exact coverage against `power-query/manifest.json`, and reports parser locations for failures. It also runs a negative regression containing the confirmed reserved parameter `(error as list)` and requires the parser to report `KeywordError` where an identifier is expected, plus a positive `(issue as list)` regression. This is syntax validation only; parser success is not native Power Query or Excel execution.

## Authoritative snapshot and fail-closed behavior

`fact_Operations` is the only query intended for a physical Excel load. Its tagged schema is:

| Column | Type | Meaning |
| --- | --- | --- |
| `RecordType` | text | `STATUS`, `FACT`, `DIAGNOSTIC`, or `AGGREGATE` |
| `SnapshotId` | text | UTC evaluation identifier |
| `EvaluationTimestampUtc` | text | fixed UTC ISO-8601 timestamp for the completed evaluation |
| `Status` | text | `VALID`, `WARNING`, or `INVALID` |
| `Severity`, `Code`, `Message` | text | diagnostic/status fields |
| `SourceFile`, `SourceRow`, `Plant`, `WeekStart` | lineage/date | source identity and row context |
| `PlannedUnits`, `ProducedUnits`, `ScrapUnits`, `GoodUnits` | integer | validated fact values |
| `MetricLevel`, `MetricScope` | text | `ROW`, `PLANT`, or `ORGANIZATION` context |
| `PlannedTotal`, `ProducedTotal`, `ScrapTotal`, `GoodTotal` | integer | aggregate totals |
| `Attainment`, `ScrapRate` | number nullable | ratios of sums; null means `N/A` in presentation |
| `FileCount`, `RowCount`, `WeekCount` | integer | completed status counts |
| `FirstWeek`, `LastWeek` | date nullable | completed status week range |
| `DiagnosticCount`, `ErrorCount`, `WarningCount` | integer | completed status diagnostic counts |

`VALID` publishes facts, aggregates, diagnostics, and status. `WARNING` publishes the same with a warning status. `INVALID` publishes status and diagnostics only; no fact or business aggregate rows are emitted. This prevents partial current values from being presented as valid. Diagnostic precedence is discovery/configuration, workbook/schema and row validation, business validation, then warnings. Once a higher-precedence error exists, lower-precedence checks are suppressed so an unavailable file or rejected row cannot manufacture `MISSING_PLANT_WEEK` or other secondary errors.

`agg_WeeklyPerformance` and `rpt_RefreshStatus` are connection-only filters over the same snapshot. They are not independent evaluations. The timestamp is generated once per evaluation with `DateTimeZone.FixedUtcNow()` and copied to every row; it means the last completed evaluation, not proof that a latest refresh attempt succeeded. A cancelled refresh, engine failure, or crash can leave a cached snapshot; the operator must inspect status and timestamp after every refresh. Absolute stale-cache prevention is not claimed.

## KPI semantics

For every plant/week and organization/week:

```text
Attainment = SUM(ProducedUnits) / SUM(PlannedUnits)
Scrap Rate  = SUM(ScrapUnits) / SUM(ProducedUnits)
Good Units  = SUM(ProducedUnits) - SUM(ScrapUnits)
```

Ratios are not averaged and are not rounded before aggregation. A zero denominator is null in the snapshot and must be shown as `N/A` by a later presentation layer; other metrics remain available.

## Operator validation package

`scripts/build_technical_workbook.ps1` performs path and reparse-point preflight, writes only to a dedicated evidence output, verifies rectangular configuration tables and persisted query formulas, uses the `$Workbook$`/`Location=fact_Operations` Mashup candidate, and returns a distinct unverified-load exit code. It never writes a fallback log to an unvalidated path, overwrites the repository or fixtures, closes another Excel session, changes global Trust Center settings, or invokes process termination.

`scripts/run_d3a_native_validation.ps1` is the later Windows operator harness. It uses one open workbook/load for baseline → update → invalid → recovery, then runs the full 30-scenario matrix in isolated copies. It refreshes the actual loaded `fact_Operations` table, checks one `STATUS`, new identity/timestamp, severity code sets, FACT/AGGREGATE counts, every fact key/value/lineage, actual nullable ratio columns, Excel serial dates, invalid suppression and the independent native KPI/fact oracle, and writes uniform CSV/JSON evidence. Relocation and repeated refresh are executable; controlled interruption/recovery and S27 native discovery have explicit manual evidence gates. An observation window is not a hard timeout for a blocking Excel call; the safe interruption procedure never kills a process. A missing Excel COM surface, cancellation or unverified load is reported as `NOT RUN`; no PASS is inferred from absence of a COM exception. Evidence must remain outside Git.

`scripts/test_d3a_native_validation.ps1` reuses the same pure validator module without COM and rejects mutated ratios, null/zero changes, stale identity, invalid dates, missing oracle scenarios, bad codes and counts.

`stg_Operations` preserves `CORRUPT_EXPECTED_WORKBOOK` for workbook/provider failures that `fn_ReadOperations` handles explicitly. If the reader itself raises an unexpected implementation exception outside those controlled branches, the staging fallback emits `READER_EXECUTION_ERROR`, retains only the safe source filename and expected plant, and does not expose exception text, absolute paths or source values. This remains fail-closed and does not change the snapshot schema.

### Private reader troubleshooting

Do not expose reader exceptions in the public snapshot. For a private operator investigation, copy the workbook and M sources outside the repository, keep the original `stg_Operations.m` under version control, and temporarily inspect the `ReadTry[Error][Message]` value in a disposable local copy or through Excel's private Power Query diagnostics. Record the original exception, source filename and plant only in private evidence, then discard the instrumented copy and rerun the unmodified query. Never commit raw exception text, absolute paths or source values, and never convert this troubleshooting path into a public diagnostic.

The Cloud environment is Linux, so this harness is deliberately not run by D3a/CR-D3-01.

## Execution boundary

The current Cloud environment is Linux and has no Microsoft 365 Excel Desktop, native Power Query engine, or Windows COM surface. Therefore D3a provides source M and preparation tooling only. Native query evaluation, load verification, Refresh All, error recovery, and cache-failure behavior remain **NOT RUN** and require a separate operator run in D3c/D5.

## Formula Firewall retest

The source-access boundary is statically and COM-free validated, but Formula Firewall compatibility is a native Excel gate. On the target Windows Excel Desktop build, run the preparation script, set `cfg_Settings.SourceFolder` to a relocated source folder, and refresh the workbook with the normal privacy settings unchanged. Confirm that `src_SourceFolder` evaluates `Folder.Contents` without a Formula.Firewall error, that `stg_SourceFiles` completes discovery, and that only `fact_Operations` is physically loaded. Then run `scripts/run_d3a_native_validation.ps1` and retain the evidence directory outside the repository. A Formula.Firewall error, privacy prompt, or missing snapshot is **NOT RUN/FAIL**, not a reason to enable Fast Combine or change Trust Center policy.
