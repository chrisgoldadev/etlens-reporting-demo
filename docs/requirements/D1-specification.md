# ETLens Reporting Automation Demo — D1 Specification

**Status:** D1 documentation baseline; implementation has not started.
**Version:** 1.0 (2026-12-20)
**Repository:** [chrisgoldadev/etlens-reporting-demo](https://github.com/chrisgoldadev/etlens-reporting-demo)
**Product Owner:** Krzysztof Golda
**Independent review:** Sol
**Delivery owner:** Luna

This document records the approved Part A requirements and the D1 architecture baseline. It is intentionally limited to requirements, architecture, feasibility, validation planning, risks, and open decisions. It does not contain a workbook, Excel files, Power Query M, dashboard implementation, product tests, screenshots, or a release artifact.

## 1. D1 boundary and governance

The approved delivery sequence is:

| Stage | Scope | State in this PR |
| --- | --- | --- |
| D1 | Requirements and architecture documentation | This document only |
| D2 | Deterministic source fixtures and independent tests | Not started |
| D3 | Native Power Query implementation and workbook integration approach | Not started |
| D4 | Dashboard and complete workbook | Not started |
| D5 | Owner/operator native Excel Desktop validation and independent review | Not started |
| D6 | User documentation, real screenshots, license decision, and release | Not started |
| D7 | Separate ETLens website update after demo release | Not started |

Each stage requires an explicit Product Owner GO. This D1 change does not authorize automatic continuation to D2, website changes, Cloudflare changes, deployment, merge, or public release. The repository remains **In preparation**.

## 2. Purpose and approved scope

The project will demonstrate a real, downloadable Excel reporting-automation solution for a fictional manufacturing organization with three plants. Each plant maintains one weekly Excel source file. Central management consolidates those files with native Power Query and views consistent KPIs in Excel.

All data is synthetic. The project must not claim client work, savings, measured ROI, or other unverified outcomes.

The target runtime is Microsoft 365 Excel Desktop for Windows. The delivered end-user solution must not require VBA, macros, Power Pivot, an external database, a server, or a runtime Python dependency. Python may be used for development, fixture generation, and independent validation only; it is not part of the end-user refresh. Mac and Excel Web compatibility are not acceptance requirements.

## 3. Product decisions

The dashboard exposes these approved KPIs:

- Production Plan Attainment;
- Scrap Rate;
- Good Units.

Production and plan volumes remain visible as supporting measures. The default view uses an explicit **Latest** mode and also provides a historical week selector; adding a new week must not require a manual selection change. Critical data-quality errors fail closed: partial organization KPIs must never be presented as valid.

The visual direction is professional and minimalist with ETLens visual identity, green accents, accessible contrast, and English labels. The v1 plant roster is fixed to A, B, and C. Configuration exposes the expected roster and mapping, but does not promise arbitrary plant onboarding.

## 4. Source contract

### 4.1 Folder and file discovery

The user-configured `data/` folder contains exactly these expected source filenames (case-insensitive matching on Windows):

- `plant-a.xlsx`
- `plant-b.xlsx`
- `plant-c.xlsx`

The solution reads only the configured folder, never subfolders, and rejects ambiguous duplicates. Excel lock files beginning with `~$` are ignored. Other unrelated files are ignored but recorded as informational diagnostics. No developer-specific absolute paths may be hardcoded. The user guide must explain how to configure the folder after moving or extracting the project.

### 4.2 Workbook and table contract

Each expected workbook contains an Excel Table named `Operations` with these required columns:

| Column | Contract |
| --- | --- |
| `WeekStart` | Date, Monday, non-null, and without a time component |
| `Plant` | Non-null text; exactly `A`, `B`, or `C`; must match the source filename |
| `PlannedUnits` | Non-negative whole number, non-null |
| `ProducedUnits` | Non-negative whole number, non-null; gross production including scrap |
| `ScrapUnits` | Non-negative whole number, non-null, and no greater than `ProducedUnits` |

Columns may be reordered. Extra columns are ignored and may be logged. Invalid or ambiguous text dates and numbers must not be silently coerced. The grain and unique business key are `WeekStart + Plant`.

### 4.3 Completeness

For every Monday from the earliest to the latest valid observed week, exactly one row must exist for each expected plant. The validator detects internal missing weeks and missing plant/week combinations. Empty inputs are invalid. A wholly absent future week cannot be inferred without an external reporting calendar and must not be claimed as detectable.

## 5. Deterministic synthetic baseline and update scenario

The baseline source data is exactly 12 rows across four complete weeks. Each row is stored in the source workbook for its plant.

| WeekStart | Plant | PlannedUnits | ProducedUnits | ScrapUnits |
| --- | --- | ---: | ---: | ---: |
| 2026-11-23 | A | 1000 | 950 | 30 |
| 2026-11-23 | B | 1000 | 920 | 25 |
| 2026-11-23 | C | 1000 | 950 | 35 |
| 2026-11-30 | A | 1000 | 980 | 28 |
| 2026-11-30 | B | 1000 | 960 | 27 |
| 2026-11-30 | C | 1000 | 970 | 30 |
| 2026-12-07 | A | 1000 | 970 | 25 |
| 2026-12-07 | B | 1000 | 950 | 28 |
| 2026-12-07 | C | 1000 | 960 | 27 |
| 2026-12-14 | A | 1000 | 1020 | 20 |
| 2026-12-14 | B | 1000 | 980 | 25 |
| 2026-12-14 | C | 1000 | 1000 | 25 |

The append scenario adds one row to each existing source table; it must not create a second file in `data/` and must leave the baseline files recoverable by copy/restore instructions.

| WeekStart | Plant | PlannedUnits | ProducedUnits | ScrapUnits |
| --- | --- | ---: | ---: | ---: |
| 2026-12-21 | A | 1000 | 1000 | 20 |
| 2026-12-21 | B | 1000 | 960 | 22 |
| 2026-12-21 | C | 1000 | 1000 | 20 |

Expected selected-latest-week organization totals (the dashboard's cards, not a sum across all historical weeks):

| Scenario | Rows | Weeks | Latest week | Planned | Produced | Scrap | Good units | Attainment | Scrap rate |
| --- | ---: | ---: | --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Baseline | 12 | 4 | 2026-12-14 | 3000 | 3000 | 70 | 2930 | 100.00% | 2.33% |
| After update | 15 | 5 | 2026-12-21 | 3000 | 2960 | 62 | 2898 | 98.67% | 2.09% |

Expected historical totals for the baseline are:

| WeekStart | Planned | Produced | Scrap | Good units |
| --- | ---: | ---: | ---: | ---: |
| 2026-11-23 | 3000 | 2820 | 90 | 2730 |
| 2026-11-30 | 3000 | 2910 | 85 | 2825 |
| 2026-12-07 | 3000 | 2880 | 80 | 2800 |

Independent expected results must be stored in D2 test fixtures. Baseline files must remain unchanged by the update scenario and must be restorable.

## 6. KPI semantics

All aggregations use ratios of sums, never arithmetic averages of plant percentages:

```text
Attainment = SUM(ProducedUnits) / SUM(PlannedUnits)
Scrap Rate  = SUM(ScrapUnits) / SUM(ProducedUnits)
Good Units  = SUM(ProducedUnits) - SUM(ScrapUnits)
```

Attainment may exceed 100%. A zero denominator produces `N/A` for the affected ratio and a warning; it must not be rendered as 0%. Ratios keep full precision internally and display two decimal places. Demonstration targets are synthetic and configurable: attainment `>= 100%` and scrap rate `<= 3%`. Good Units has no invented target. No KPI or trend is valid while the snapshot status is `INVALID`.

## 7. Workbook information architecture

The target workbook is `report/ETLens_Weekly_Reporting.xlsx` with these sheets:

| Sheet | Required responsibility |
| --- | --- |
| `Dashboard` | Selected week/date, three KPI cards, supporting volumes, plant comparison, historical trends, data status, last successfully evaluated snapshot timestamp, and reporting coverage. Latest mode is the default. Invalid selections show clear `N/A`, never a silent fallback. |
| `Weekly` | Validated plant/week results and organization totals. |
| `Data` | Consolidated validated records, including source-file/row lineage. |
| `Quality` | Severity, error code, file, plant, week/row where known, actionable message, coverage, and refresh status. |
| `Settings` | Source path, expected plant mapping, synthetic targets, and clear setup/refresh instructions. |

Week labels must be date-based or ISO year/week to avoid year-boundary ambiguity. Trend data covers the full validated history; selected-week cards and plant comparison reflect the selected week. Native formulas, tables, and charts must not require manually extending formulas after appending data.

The workbook must be usable by a nontechnical Windows Excel user with documented initial path and trust/privacy setup. Instructions must never ask the user to disable security globally. It must not include real client identifiers.

## 8. Proposed Power Query architecture

The logical query layers are:

```text
cfg_Settings + cfg_Plants
          |
          v
   stg_SourceFiles  -- discovers only the configured folder and expected files
          |
          v
   fn_ReadOperations -- extracts Operations and preserves file/row lineage
          |
          v
   stg_Operations   -- schema and type normalization without silent coercion
          |
          v
   dq_Validation    -- diagnostics, completeness, duplicate and business rules
          |
          v
   fact_Operations  -- authoritative validated snapshot with status metadata
          |
          +--> agg_WeeklyPerformance --> Weekly / Dashboard views
          |
          +--> rpt_RefreshStatus ------> Dashboard / Quality views
```

Intermediate queries should be Connection Only where appropriate. The final D3 design must separate discovery, extraction, schema/type validation, business validation, consolidation, and presentation while keeping one authoritative loaded snapshot so independent outputs cannot disagree about validity. Logical names may be adjusted only with documented rationale. Source M files must match the embedded queries in the delivered workbook.

## 9. Data-quality contract and fail-closed behavior

### 9.1 Severity

| Status | Meaning |
| --- | --- |
| `VALID` | No errors and no warnings |
| `WARNING` | No errors and at least one warning |
| `INVALID` | At least one critical error |

`ERROR` conditions are:

- missing expected file;
- unreadable or corrupt expected workbook;
- missing `Operations` table or required column;
- null or invalid types;
- fractional or negative counts;
- non-Monday date;
- unknown or filename-mismatched plant;
- duplicate business key;
- missing plant/week or internal whole week;
- empty dataset;
- `ScrapUnits > ProducedUnits`;
- invalid source folder or configuration.

`WARNING` conditions are zero plan or zero production; only the affected ratio is `N/A`. `INFO` records ignored unrelated files and optional extra columns.

Expected data errors must become diagnostic records, not uncaught query failures that leave stale results appearing current. On `INVALID`, all business KPI cards, plant metrics, and trends are suppressed or clearly unavailable while diagnostics remain visible. A corrected input followed by `Refresh All` must restore valid results without code changes.

### 9.2 Excel engine limitation

Without VBA, an unexpected engine failure, cancellation, blocked refresh, or crash can leave a last loaded snapshot in place. The design must not claim an absolute automatic stale-data guarantee. Background refresh should be disabled where supported. The timestamp is the **last successfully evaluated snapshot**, not a claim about the latest refresh attempt. Documentation must state that a failed or cancelled refresh invalidates use of cached values. Actual Excel behavior must be tested. If an engine-level failure cannot be surfaced automatically, the residual limitation must be prominent and Product Owner acceptance is required before release.

## 10. Repository deliverables and exclusions

The eventual repository structure is:

```text
README.md
docs/requirements/D1-specification.md
docs/architecture/                 # D1/D3 architecture notes as approved
data/                              # D2 baseline source workbooks
report/ETLens_Weekly_Reporting.xlsx
power-query/                       # D3 source M files
scenarios/                         # D2 update and negative fixtures
tests/                             # independent expected results and scripts
assets/                            # real Excel screenshots after D5 validation
docs/user-guide.pdf                # D6 only
```

D1 creates no source XLSX, workbook, M file, dashboard, synthetic data files, product test suite, fake screenshots, downloadable release, or license. License choice is deferred to the owner and must not be selected silently. Public documentation, code, and comments are English; owner progress reports are Polish.

## 11. Acceptance gates and evidence plan

The following gates are approved for later stages. They are **not run by D1** and must not be represented as PASS here.

| Gate | Expected evidence | D1 status |
| --- | --- | --- |
| AC-01 | Three expected files discovered and imported | NOT RUN — D2/D3 |
| AC-02 | 12 baseline records and four complete weeks | NOT RUN — D2/D3 |
| AC-03 | Exact baseline and historical KPI results, including weighted aggregation | NOT RUN — D2/D3 |
| AC-04 | One row per plant appended without changing M/formulas | NOT RUN — D2/D4 |
| AC-05 | 15 records and five complete weeks after update | NOT RUN — D2/D4 |
| AC-06 | Latest mode updates to 2026-12-21 and historical selector works | NOT RUN — D4/D5 |
| AC-07 | Missing file/plant-week/internal whole week -> INVALID | NOT RUN — D2/D3 |
| AC-08 | Duplicate key -> INVALID | NOT RUN — D2/D3 |
| AC-09 | Missing table/column or invalid types -> INVALID | NOT RUN — D2/D3 |
| AC-10 | Negative/fractional values, scrap overflow, plant mismatch, non-Monday -> INVALID | NOT RUN — D2/D3 |
| AC-11 | Zero denominator -> warning and affected ratio N/A | NOT RUN — D2/D3 |
| AC-12 | Move project, configure path, and refresh | NOT RUN — D5 |
| AC-13 | Correct input restores a valid dashboard | NOT RUN — D4/D5 |
| AC-14 | Real native `Refresh All`, expected errors, and unexpected failure/cancellation behavior in Microsoft 365 Excel Desktop Windows | NOT RUN — D5; Python cannot substitute |
| AC-15 | No private data, machine-specific paths, hidden dependencies, or macros | NOT RUN — D4/D5 |

## 12. D1 feasibility review

### 12.1 Native Power Query workbook creation

The current Cloud environment is Linux-based and does not provide Microsoft 365 Excel Desktop, the native Power Query engine, or a Windows Excel COM automation surface. D1 can define and review the architecture, contracts, fixtures, and independent arithmetic, but it cannot create or validate a genuine native Power Query workbook here. A fake/static workbook would violate the specification and is explicitly not proposed.

**Operator path:** D3/D4 should be completed by an operator on a Windows machine with Microsoft 365 Excel Desktop. The operator should create or update the workbook using native Power Query, embed the reviewed M queries, run actual `Refresh All`, capture query dependencies and diagnostics, and preserve the workbook as the source of truth. The operator must record Excel version, refresh outcome, error/cancellation behavior, and evidence for AC-14. If Excel COM automation is available and approved, it may assist reproducibly, but it must drive the real Excel engine and cannot be replaced by Python calculations.

### 12.2 Snapshot coherence and fail-closed behavior

The single authoritative `fact_Operations` snapshot with status metadata is feasible as an architecture. It can keep dashboard views, diagnostics, and timestamp aligned. The residual risk is an engine-level failure that leaves cached cells loaded; Excel's behavior must be observed in D5 before any stronger guarantee is claimed. Product Owner acceptance is required for any residual limitation.

### 12.3 Latest and historical selection without VBA

Latest/historical selection is feasible with a Settings/control table, a validated snapshot, native formulas/tables/charts, and a default Latest mode that resolves to the maximum validated `WeekStart`. The design must ensure invalid selections return `N/A` and do not silently fall back. D3/D4 must prove that appending a week changes Latest automatically without manual formula extension or VBA.

### 12.4 Portable source path

Portability is feasible if the source path is a documented Settings value, not a hardcoded developer path. The operator procedure must cover moving/extracting the project, setting the folder, trust/privacy prompts, and refreshing. A path error is an `INVALID` diagnostic, not a stale-success result.

### 12.5 KPI accuracy

The approved KPI formulas are deterministic and independently checkable. For the baseline latest week (2026-12-14), totals are planned `3000`, produced `3000`, scrap `70`, and good units `2930`, giving `100.00%` attainment and `2.33%` scrap rate. For the appended latest week (2026-12-21), totals are planned `3000`, produced `2960`, scrap `62`, and good units `2898`, giving `98.67%` attainment and `2.09%` scrap rate. These calculations are requirements evidence only; they do not validate Excel or Power Query behavior.

## 13. D1 validation performed

- Confirmed the repository is public and the default branch is `main`.
- Confirmed the clean local checkout and remote `main` both equal `600d5bd10dcde530e55e7d5d0a7e6f36c615ccea` before editing.
- Confirmed the existing README makes no claim that the demo exists or works.
- Preserved all approved source contracts, rows, expected totals, KPI semantics, fail-closed rules, acceptance gates, deliverables, and governance boundaries from Part A.
- Independently recomputed the two organization-level KPI snapshots and the three historical totals above.
- Checked all Markdown links in this document resolve to the public repository or local section anchors; no link claims a file that does not exist.
- `git diff --check` is required before commit and the final Draft PR will report its result.

No Excel, Power Query, workbook, native refresh, browser production, or product acceptance test is marked PASS by D1.

## 14. Risks and open owner decisions

1. **Native Excel availability:** a Windows Microsoft 365 Excel Desktop operator is required for D3–D5 and AC-14.
2. **Engine-level stale snapshot:** the residual limitation must be tested and accepted before release; do not overstate fail-closed behavior.
3. **Physical query/load design:** D3 must review whether the authoritative tagged snapshot is best implemented with the proposed query names and load settings.
4. **Fixture/workbook generation:** D2 must choose a reproducible way to create the three baseline workbooks without adding a runtime Python dependency.
5. **License:** the owner must choose a license before D6/public release.
6. **Screenshots:** only real Excel screenshots after native validation may be added in D6; no generated or simulated report images.
7. **Website integration:** D7 is separate and cannot start from this PR.

## 15. D1 recommendation

**Recommendation: conditional GO to D2 after Product Owner and Sol review.** The business requirements and architecture are internally consistent, the KPI math is reproducible, and the native Excel limitation is explicit. D2 should begin only after this Draft PR is independently reviewed and the owner confirms the D2 fixture/test scope. No D2 implementation, workbook creation, Power Query code, merge, release, or deployment is included here.
