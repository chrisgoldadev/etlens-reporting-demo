from __future__ import annotations

import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
BUILDER = ROOT / "scripts" / "build_d4_excel_dashboard.ps1"
MANIFEST = ROOT / "power-query" / "manifest.json"


def test_d4_builder_is_windows_com_only_and_preserves_power_query_boundary() -> None:
    text = BUILDER.read_text(encoding="utf-8")
    assert "New-Object -ComObject Excel.Application" in text
    assert "Copy-Item -LiteralPath $resolvedTemplate" in text
    assert "fact_Operations" in text
    assert "tbl_fact_Operations" in text
    assert "Refresh All" in text
    assert "openpyxl" not in text.lower()
    assert "Power Query formulas" in text
    assert "Queries.Add" not in text
    assert "WorkbookTemplate must use .xlsx" in text


def test_d4_builder_exposes_required_visible_layout_and_kpis() -> None:
    text = BUILDER.read_text(encoding="utf-8")
    for label in (
        '"Dashboard"',
        '"Weekly"',
        '"Data"',
        '"Quality"',
        '"Settings"',
        "ETLens — Weekly Operations Performance",
        "Manufacturing Reporting Automation Demo",
        "Production Attainment (%)",
        "Scrap Rate (%)",
        "Produced Units",
        "Good Units",
        "WeeklyWeeks",
        "WeeklyAttainmentTarget",
        "WeeklyScrapTarget",
        "Evaluation timestamp (UTC)",
        "Last successful refresh (UTC)",
        "Latest available week",
    ):
        assert label in text


def test_d4_builder_uses_the_manifest_query_count_without_adding_queries() -> None:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    assert len(manifest["query_order"]) == 11
    text = BUILDER.read_text(encoding="utf-8")
    assert "manifest.query_order" in text
    assert "actualNames.Count -ne $manifestNames.Count" in text
    assert "The copied workbook does not contain the accepted 11-query manifest." in text


def test_d4_documentation_keeps_native_excel_as_an_explicit_operator_gate() -> None:
    docs = (ROOT / "docs" / "architecture" / "D4-excel-dashboard.md").read_text(encoding="utf-8")
    assert "Microsoft 365 Excel Desktop" in docs
    assert "Native Excel Desktop execution and visual acceptance are operator gates." in docs
    assert "S22" in docs and "S27" in docs and "Excel 1904" in docs


def test_d4_corrections_keep_snapshot_hidden_and_data_fact_only() -> None:
    text = BUILDER.read_text(encoding="utf-8")
    assert "[AllowEmptyString()]" in text
    assert 'Set-Formula $weekly.Range("AA5") \'=VSTACK("Latest available week",A5#)\'' in text
    assert 'Set-WorkbookName $workbook "WeekOptions" \'=Weekly!$AA$5#\'' in text
    assert 'Set-WorkbookName $workbook "WeekOptions" \'=VSTACK' not in text
    assert '$weekly.Columns.Item(27).Hidden = $true' in text
    assert 'Set-WorkbookName $workbook "SelectedWeek"' in text
    assert 'Set-MergedText $quality "F13:M16"' in text
    assert 'Set-MergedText $dataView "A1:AE1"' in text
    assert '$factSheet.Visible = 0' in text
    assert '$factFilter = $factTableName + \'[RecordType]="FACT"\'' in text
    assert 'Quality!$B$3="INVALID"' in text
    assert 'SelectedWeek=""' in text


def test_d4_formula_assignment_keeps_original_com_error_context() -> None:
    text = BUILDER.read_text(encoding="utf-8")
    assert "FORMULA2_ASSIGNMENT_ERROR worksheet=" in text
    assert "method=Formula2" in text
    assert "original=$($originalException.Message)" in text
    assert "$target.Formula2 = $Formula" in text
    assert "$target.Formula = $Formula" not in text
    assert "WORKBOOK_NAME_ASSIGNMENT_ERROR name=" in text
    assert "DATA_VALIDATION_ASSIGNMENT_ERROR worksheet=" in text
