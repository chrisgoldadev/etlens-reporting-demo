# D4 Excel dashboard

The D4 deliverable is a presentation layer for the accepted D3 technical workbook. It keeps the eleven Power Query queries and the single physical `fact_Operations` load unchanged. The dashboard, weekly history, quality view and instructions are native Excel formulas, tables and charts; no VBA, macros, Power Pivot or external service is used.

## Build on Windows

Microsoft 365 Excel Desktop is required. Run PowerShell from a checkout of this repository and provide a copy destination outside the checkout. The source workbook is opened read/write only after it has been copied, so the accepted D3 workbook is not modified.

```powershell
pwsh -NoLogo -NoProfile -File .\scripts\build_d4_excel_dashboard.ps1 `
  -WorkbookTemplate 'C:\path\to\ETLens_D3a_Technical.xlsx' `
  -OutputPath 'C:\path\to\output\ETLens_Reporting_Demo.xlsx' `
  -Verbose
```

The output path must not already exist and must be outside the repository. The script refuses to overwrite the template, rejects reparse-point paths, verifies the eleven-query manifest and reuses the existing physical `tbl_fact_Operations` table as `Data`.

## Workbook layout

Visible sheets are ordered as follows:

1. `Dashboard` — latest-week mode or a historical week selection, four KPI cards, plant comparison and two weekly trend charts.
2. `Weekly` — formula-driven organization and plant history from the authoritative snapshot.
3. `Data` — a formula-only FACT view with filters; the physical `fact_Operations` table remains on a hidden technical sheet.
4. `Quality` — status, evaluation timestamp, counts and diagnostic messages.
5. `Settings` — existing source configuration plus the four-step refresh instruction.

Other technical sheets remain hidden but can be unhidden in Excel. The reporting-period selector defaults to `Latest available week`; choosing a historical date is reversible by selecting `Latest available week` again. The selector uses the `Weekly` spill range as its validation list. Refreshing the existing Power Query load adds new weeks to the formulas and charts without a second integration engine.

The dashboard uses the snapshot's completed `EvaluationTimestampUtc` for `Last successful refresh (UTC)`; it never uses `NOW()`. When the available snapshot is `INVALID`, that field and the KPI cards show `N/A` unless a reliable successful timestamp is present in the available snapshot. A failed refresh can leave previously saved data in the workbook, so the `Quality` sheet and the Excel Refresh All result must be checked before using the report.

## Acceptance checks

After the operator runs Refresh All with the accepted baseline, the latest W51 values should be:

- Planned Units: 3,000
- Produced Units: 3,000
- Scrap Units: 70
- Good Units: 2,930
- Production Attainment: 100.00%
- Scrap Rate: 2.33%

After W52 is added to the source folder and Refresh All completes, the W52 values should be 3,000 planned, 2,960 produced, 62 scrap, 2,898 good, 98.67% attainment and 2.09% scrap rate. The operator should also confirm that the selected week updates the cards and plant table and that both charts include W52.

Native Excel Desktop execution and visual acceptance are operator gates. They have not been run in the Linux CI environment. The previously accepted D3 limitations (S22, S27, controlled interruption/recovery and Excel 1904) remain unchanged.
