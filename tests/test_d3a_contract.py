from __future__ import annotations

import json
import re
from pathlib import Path

from test_d2_fixtures import EXPECTED_PATH, SCENARIOS_DIR, evaluate_folder


REPOSITORY_ROOT = Path(__file__).resolve().parents[1]
POWER_QUERY_DIR = REPOSITORY_ROOT / "power-query"
MANIFEST_PATH = POWER_QUERY_DIR / "manifest.json"
MATRIX_PATH = REPOSITORY_ROOT / "tests" / "d3a_scenario_matrix.json"
KPI_PATH = REPOSITORY_ROOT / "tests" / "d3a_expected_kpis.json"
OPERATOR_SCRIPT = REPOSITORY_ROOT / "scripts" / "build_technical_workbook.ps1"
NATIVE_OPERATOR_SCRIPT = REPOSITORY_ROOT / "scripts" / "run_d3a_native_validation.ps1"
D3_OPERATOR_GATE = REPOSITORY_ROOT / "scripts" / "run_d3a_d3_operator_gate.ps1"
OPERATOR_CASES = REPOSITORY_ROOT / "tests" / "d3a_operator_cases.json"
CONFIGURATION_CASES = REPOSITORY_ROOT / "tests" / "d3a_configuration_cases.json"
NATIVE_ORACLE = REPOSITORY_ROOT / "tests" / "d3a_native_kpi_oracle.json"
DATE_CASES = REPOSITORY_ROOT / "tests" / "d3a_date_representation_cases.json"
S27_TEST_QUERY = REPOSITORY_ROOT / "tests" / "d3a_s27_discovery_test.m"
FORMULA_MODULE = REPOSITORY_ROOT / "scripts" / "FormulaRoundTrip.psm1"
FORMULA_TEST = REPOSITORY_ROOT / "scripts" / "test_formula_roundtrip.ps1"


def load_manifest() -> dict[str, object]:
    return json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))


def test_manifest_has_a_topological_query_order_and_single_authoritative_load() -> None:
    manifest = load_manifest()
    entries = manifest["query_order"]
    seen: set[str] = set()
    for entry in entries:
        assert (POWER_QUERY_DIR / entry["file"]).is_file()
        assert set(entry["dependencies"]).issubset(seen)
        seen.add(entry["name"])
    assert manifest["authoritative_query"] == "fact_Operations"
    assert [entry["name"] for entry in entries if entry["load"] == "authoritative-snapshot"] == ["fact_Operations"]
    assert set(manifest["load_plan"]["connection_only"]) == seen - {"fact_Operations"}


def test_m_sources_cover_contract_layers_and_diagnostics_without_local_paths() -> None:
    source = "\n".join(path.read_text(encoding="utf-8") for path in sorted(POWER_QUERY_DIR.glob("*.m")))
    for token in (
        "Excel.CurrentWorkbook",
        "Folder.Contents",
        "Excel.Workbook",
        "Kind",
        "Operations",
        "Table.FromRecords",
        "RecordType",
        "SnapshotId",
        "EvaluationTimestampUtc",
        "FileCount",
        "RowCount",
        "WeekCount",
        "DiagnosticCount",
        "ErrorCount",
        "WarningCount",
        "INVALID",
        "ZERO_PLAN",
        "ZERO_PRODUCTION",
        "MISSING_EXPECTED_FILE",
        "INVALID_FOLDER_CONFIGURATION",
        "CORRUPT_EXPECTED_WORKBOOK",
        "READER_EXECUTION_ERROR",
        "MISSING_OPERATIONS_TABLE",
        "AMBIGUOUS_OPERATIONS_TABLE",
        "MISSING_REQUIRED_COLUMN",
        "NULL_VALUE",
        "INVALID_TYPE",
        "DATE_HAS_TIME",
        "NON_MONDAY_DATE",
        "NEGATIVE_COUNT",
        "FRACTIONAL_COUNT",
        "PLANT_FILENAME_MISMATCH",
        "UNKNOWN_PLANT",
        "EMPTY_DATASET",
        "INFO_LOCK_FILE",
        "INFO_UNRELATED_FILE",
        "INFO_SUBFOLDER_IGNORED",
        "INFO_EXTRA_COLUMNS",
        "MISSING_INTERNAL_WEEK",
        "MISSING_PLANT_WEEK",
        "DUPLICATE_BUSINESS_KEY",
        "SCRAP_GREATER_THAN_PRODUCED",
        "AMBIGUOUS_EXPECTED_FILE",
        "fn_DiscoverExpectedFiles",
    ):
        assert token in source, token
    assert not re.search(r"(?:/workspace|/home/|/Users/|[A-Za-z]:\\)", source)


def test_m_parser_gate_is_pinned_manifest_driven_and_runs_on_push_and_pull_request() -> None:
    package = json.loads((REPOSITORY_ROOT / "package.json").read_text(encoding="utf-8"))
    lockfile = json.loads((REPOSITORY_ROOT / "package-lock.json").read_text(encoding="utf-8"))
    workflow = (REPOSITORY_ROOT / ".github/workflows/d3a-runtime-readiness.yml").read_text(encoding="utf-8")
    parser_script = (REPOSITORY_ROOT / "scripts/validate_m_syntax.mjs").read_text(encoding="utf-8")
    assert package["dependencies"]["@microsoft/powerquery-parser"] == "6.1.0"
    assert lockfile["packages"]["node_modules/@microsoft/powerquery-parser"]["version"] == "6.1.0"
    for token in ("manifest.json", "negative_reserved_parameter.m", "positive_reserved_parameter.m", "KeywordError", "lineNumber"):
        assert token in parser_script
    for token in ("push:", "pull_request:", "setup-node@v4", "npm ci", "npm run validate:m", "permissions:\n  contents: read"):
        assert token in workflow


def test_unexpected_reader_failures_are_distinguished_from_corrupt_workbooks() -> None:
    staging = (POWER_QUERY_DIR / "stg_Operations.m").read_text(encoding="utf-8")
    assert '"READER_EXECUTION_ERROR"' in staging
    assert '"CORRUPT_EXPECTED_WORKBOOK"' not in staging
    assert "ReadTry[HasError]" in staging
    assert "ReadTry[Error]" not in staging


def test_snapshot_contract_is_documented_and_fail_closed() -> None:
    contract = (REPOSITORY_ROOT / "docs/architecture/D3a-output-contract.md").read_text(encoding="utf-8")
    architecture = (REPOSITORY_ROOT / "docs/architecture/D3a-power-query-engine.md").read_text(encoding="utf-8")
    for token in ("STATUS", "FACT", "DIAGNOSTIC", "AGGREGATE", "INVALID", "N/A", "last completed evaluation"):
        assert token in contract
    for token in ("Folder.Contents", "inactive worksheet", "B3", "case normalization", "not claim"):
        assert token.lower() in architecture.lower()


def test_native_scenario_matrix_covers_all_d2_scenarios_and_marks_native_not_run() -> None:
    central = json.loads(EXPECTED_PATH.read_text(encoding="utf-8"))
    matrix = json.loads(MATRIX_PATH.read_text(encoding="utf-8"))
    assert len(central) == 30
    assert {row["scenario"] for row in matrix["scenarios"]} == {row["scenario"] for row in central}
    assert all(row["native_status"] == "NOT RUN" for row in matrix["scenarios"])
    by_name = {row["scenario"]: row for row in matrix["scenarios"]}
    for expected in central:
        row = by_name[expected["scenario"]]
        assert row["status"] == expected["status"]
        assert row["error_codes"] == expected["error_codes"]
        assert row["warning_codes"] == expected["warning_codes"]
        assert row["info_codes"] == expected["info_codes"]
        if expected["status"] == "INVALID":
            assert row["expected_fact_rows"] == 0
            assert row["expected_aggregate_rows"] == 0


def test_weekly_zero_denominator_kpis_match_independent_expected_values() -> None:
    expected = json.loads(KPI_PATH.read_text(encoding="utf-8"))
    assert set(expected["scenarios"]) == {
        "S09A-zero-plan-plant",
        "S09B-zero-plan-organization",
        "S10A-zero-production-plant",
        "S10B-zero-production-organization",
    }
    for scenario, scenario_expectation in expected["scenarios"].items():
        rows = evaluate_folder(SCENARIOS_DIR / scenario / "data")["rows"]
        for week, scopes in scenario_expectation["weeks"].items():
            week_rows = [row for row in rows if row["WeekStart"] == week]
            for scope, values in scopes.items():
                scoped_rows = week_rows if scope == "organization" else [row for row in week_rows if row["Plant"] == scope]
                planned = sum(row["PlannedUnits"] for row in scoped_rows)
                produced = sum(row["ProducedUnits"] for row in scoped_rows)
                scrap = sum(row["ScrapUnits"] for row in scoped_rows)
                actual = [
                    planned,
                    produced,
                    scrap,
                    produced - scrap,
                    None if planned == 0 else f"{produced}/{planned}",
                    None if produced == 0 else f"{scrap}/{produced}",
                ]
                assert actual == values, f"{scenario} {week} {scope}"


def test_operator_script_is_explicit_and_does_not_use_destructive_process_controls() -> None:
    script = OPERATOR_SCRIPT.read_text(encoding="utf-8")
    for token in ("$OutputPath", "$SourceFolder", ".Queries.Add", "Queries.Item", "Get-FileHash", "New-RectangularValues", "Assert-RectangularValues", "SELECT * FROM [fact_Operations]", "try", "finally"):
        assert token in script
    assert "[switch]$Force" not in script
    assert "Pass -Force" not in script
    assert "Test-PathWithin $resolvedOutput $resolvedSource -or" not in script
    assert "(Test-PathWithin $resolvedOutput $resolvedSource)" in script
    assert "return ,$array" in script
    lowered = script.lower()
    for forbidden in ("taskkill", "stop-process", "set-executionpolicy -scope localmachine", "trustcenter"):
        assert forbidden not in lowered
    assert not re.search(r"(?:/workspace|/home/|/Users/|[A-Za-z]:\\)", script.replace("C:\\ETLens", ""))


def test_cr_d3_01_configuration_precedence_and_typed_snapshot_contract() -> None:
    plants = (POWER_QUERY_DIR / "cfg_Plants.m").read_text(encoding="utf-8")
    settings = (POWER_QUERY_DIR / "cfg_Settings.m").read_text(encoding="utf-8")
    validation = (POWER_QUERY_DIR / "dq_Validation.m").read_text(encoding="utf-8")
    reader = (POWER_QUERY_DIR / "fn_ReadOperations.m").read_text(encoding="utf-8")
    discovery = (POWER_QUERY_DIR / "stg_SourceFiles.m").read_text(encoding="utf-8")
    for token in (
        "ExpectedKeys",
        "DUPLICATE_PLANT_CONFIGURATION",
        "MISSING_PLANT_CONFIGURATION",
        "UNEXPECTED_PLANT_CONFIGURATION",
        "DUPLICATE_SETTINGS_KEY",
        "MISSING_SETTINGS_KEY",
        "INVALID_SETTINGS_VALUE",
    ):
        assert token in plants + settings
    assert "ConfigurationHasErrors" in discovery
    assert "CanEvaluateBusinessRules" in validation
    assert "DateTimeZone.FixedUtcNow" in validation
    assert "DateTimeZone.UtcNow" not in validation
    assert "Table.Distinct" not in plants + settings
    assert "Table.TransformColumnTypes" in (POWER_QUERY_DIR / "fact_Operations.m").read_text(encoding="utf-8")
    for token in ("UNREADABLE_OPERATIONS_TABLE", "OUT_OF_RANGE", "Table.SelectColumns", "__RowReference"):
        assert token in reader


def test_native_operator_harness_is_versioned_and_safe() -> None:
    script = NATIVE_OPERATOR_SCRIPT.read_text(encoding="utf-8")
    module = (REPOSITORY_ROOT / "scripts" / "D3aNativeValidation.psm1").read_text(encoding="utf-8")
    cases = json.loads(OPERATOR_CASES.read_text(encoding="utf-8"))
    assert "WorkbookTemplate" in script
    for token in (
        "RefreshAll",
        "RefreshObservationSeconds",
        "SnapshotId",
        "EvaluationTimestampUtc",
        "expected_fact_rows",
        "expected_aggregate_rows",
        "d3a-native-validation.json",
        "d3a-native-validation.csv",
        "NOT RUN",
        "S27",
        "stale snapshot identity",
        "Date1904",
        "d3a_native_kpi_oracle.json",
        "ModelTables",
        "physical fact_Operations table",
        "externally loaded table",
    ):
        assert token in (script + module)
    lowered = script.lower()
    for forbidden in ("taskkill", "stop-process", "trustcenter", "set-executionpolicy"):
        assert forbidden not in lowered
    assert cases["sequences"][0]["cases"][:3] == [
        "S01-baseline",
        "S02-update",
        "S03-missing-expected-file",
    ]
    assert any(case["name"] == "controlled-interruption-and-recovery" for case in cases["additional_cases"])


def test_native_oracle_covers_all_valid_and_warning_facts_and_ratios() -> None:
    oracle = json.loads(NATIVE_ORACLE.read_text(encoding="utf-8"))
    central = {row["scenario"]: row for row in json.loads(EXPECTED_PATH.read_text(encoding="utf-8"))}
    expected_names = {name for name, row in central.items() if row["status"] in {"VALID", "WARNING"}}
    assert set(oracle["scenarios"]) == expected_names
    for name, scenario in oracle["scenarios"].items():
        assert scenario["facts"]
        assert scenario["weeks"]
        for scopes in scenario["weeks"].values():
            assert "organization" in scopes
            for metrics in scopes.values():
                assert set(metrics) == {"planned", "produced", "scrap", "good", "attainment", "scrap_rate"}
                assert metrics["attainment"] is None or isinstance(metrics["attainment"], (int, float))
                assert metrics["scrap_rate"] is None or isinstance(metrics["scrap_rate"], (int, float))


def test_native_oracle_values_are_independent_of_m_sources() -> None:
    oracle = json.loads(NATIVE_ORACLE.read_text(encoding="utf-8"))["scenarios"]
    for scenario_name, scenario_oracle in oracle.items():
        actual = evaluate_folder(SCENARIOS_DIR / scenario_name / "data")
        actual_facts = {
            (row["WeekStart"], row["Plant"]): (
                row["PlannedUnits"], row["ProducedUnits"], row["ScrapUnits"], row["ProducedUnits"] - row["ScrapUnits"]
            )
            for row in actual["rows"]
        }
        oracle_facts = {
            (row["WeekStart"], row["Plant"]): (row["PlannedUnits"], row["ProducedUnits"], row["ScrapUnits"], row["GoodUnits"])
            for row in scenario_oracle["facts"]
        }
        assert actual_facts == oracle_facts


def test_harness_contract_mutation_cases_are_explicit() -> None:
    script = (REPOSITORY_ROOT / "scripts" / "test_d3a_native_validation.ps1").read_text(encoding="utf-8")
    module = (REPOSITORY_ROOT / "scripts" / "D3aNativeValidation.psm1").read_text(encoding="utf-8")
    for token in ("mutated-attainment", "null-versus-zero", "old-snapshot-id", "invalid-date", "missing-scenario-oracle", "wrong-diagnostic-code", "wrong-count", "empty-snapshot-id", "unchanged-timestamp", "non-finite-ratio", "null-count", "fractional-count", "fractional-fact-units", "source-row-lineage", "invalid-status-row-count-is-not-published-fact-count", "unknown-record-type", "com-array-lower-bounds", "Expect-Fail"):
        assert token in script
    for token in ("GetLowerBound", "GetUpperBound", "Every snapshot record must have a non-empty identity", "parsable UTC timestamp", "Unknown RecordType", "Assert-NonNegativeInteger", "SourceRow lineage", "RowCount describes evaluated source rows", "TimestampUtc"):
        assert token in module
    assert "Assert-NonNegativeInteger" in module.split("Export-ModuleMember", 1)[1]


def test_warning_matrix_rows_match_the_independent_kpi_oracle() -> None:
    matrix = {row["scenario"]: row for row in json.loads(MATRIX_PATH.read_text(encoding="utf-8"))["scenarios"]}
    oracle = json.loads(NATIVE_ORACLE.read_text(encoding="utf-8"))["scenarios"]
    for name in ("S09A-zero-plan-plant", "S09B-zero-plan-organization", "S10A-zero-production-plant", "S10B-zero-production-organization"):
        assert matrix[name]["expected_fact_rows"] == len(oracle[name]["facts"])
        assert matrix[name]["expected_aggregate_rows"] == sum(len(scopes) for scopes in oracle[name]["weeks"].values())


def test_s27_uses_shared_discovery_function_and_isolates_product_load() -> None:
    discovery = (POWER_QUERY_DIR / "fn_DiscoverExpectedFiles.m").read_text(encoding="utf-8")
    production = (POWER_QUERY_DIR / "stg_SourceFiles.m").read_text(encoding="utf-8")
    test_query = S27_TEST_QUERY.read_text(encoding="utf-8")
    assert "fn_DiscoverExpectedFiles(DirectContents, Plants)" in production
    assert "fn_DiscoverExpectedFiles(SyntheticContents, cfg_Plants[Plants])" in test_query
    assert "PLANT-A.XLSX" in test_query and "plant-a.xlsx" in test_query
    assert "AMBIGUOUS_EXPECTED_FILE" in discovery
    assert "MISSING_EXPECTED_FILE" in test_query
    manifest = load_manifest()
    entry = next(item for item in manifest["query_order"] if item["name"] == "fn_DiscoverExpectedFiles")
    assert entry["load"] == "connection-only"
    operator_cases = json.loads(OPERATOR_CASES.read_text(encoding="utf-8"))
    s27_case = next(case for case in operator_cases["additional_cases"] if case["name"] == "S27-native-discovery")
    assert s27_case["dedicated_script"] == "scripts/run_d3a_s27_native.ps1"


def test_s22_and_configuration_precedence_gate_secondary_discovery_diagnostics() -> None:
    source = (POWER_QUERY_DIR / "stg_SourceFiles.m").read_text(encoding="utf-8")
    assert "DiscoveryAvailable" in source
    assert "if DiscoveryAvailable then fn_DiscoverExpectedFiles" in source
    assert "Files = if DiscoveryAvailable then Discovery[Files]" in source
    cases = json.loads(CONFIGURATION_CASES.read_text(encoding="utf-8"))["cases"]
    assert {case["name"] for case in cases} == {
        "missing-plant-table", "duplicate-plant-key", "unexpected-plant-mapping",
        "missing-settings-key", "duplicate-settings-key", "invalid-settings-value",
    }


def test_d3a_operator_revalidation_and_selective_retest_paths_are_available() -> None:
    harness = (REPOSITORY_ROOT / "scripts" / "run_d3a_native_validation.ps1").read_text(encoding="utf-8")
    snapshot = (REPOSITORY_ROOT / "scripts" / "validate_d3a_snapshot.ps1").read_text(encoding="utf-8")
    guide = (REPOSITORY_ROOT / "docs/architecture/D3a-operator-guide.md").read_text(encoding="utf-8")
    gate = D3_OPERATOR_GATE.read_text(encoding="utf-8")
    module = (REPOSITORY_ROOT / "scripts" / "D3aNativeValidation.psm1").read_text(encoding="utf-8")
    for token in ("ScenarioName", "scenarioOnly", "ConfigurationOnly", "Get-ExistingSnapshotIdentity", "S27-case-insensitive-duplicate", "run_d3a_s27_native.ps1"):
        assert token in harness
    for token in ("ConvertFrom-JsonPreservingDates", "DateKind", "JavaScriptSerializer"):
        assert token in module
    for token in ("SnapshotPath", "ScenarioName", "Assert-Snapshot", "NativeExcel = \"NOT RUN\"", "Import-Csv"):
        assert token in snapshot
    for token in ("validate_d3a_snapshot.ps1", "-ScenarioName S22-invalid-folder-configuration", "MSourceSHA256", "normalized formula text", "Final D3 acceptance scope", "cfg_Plants"):
        assert token in guide
    for token in ("s22-invalid-folder", "ConfigurationOnly", "SelfTest", "hashtable", "Invoke-GateStep", "six", "Assert-S22Result", "Assert-ConfigurationResults", "Assert-S27Result"):
        assert token in gate


def test_duplicate_plant_key_diagnostic_is_explicit() -> None:
    plants = (POWER_QUERY_DIR / "cfg_Plants.m").read_text(encoding="utf-8")
    assert "PlantKeys" in plants
    assert "duplicate plant key" in plants


def test_cr_d3_05_source_access_boundary_isolated_from_query_composition() -> None:
    manifest = load_manifest()
    source_entry = next(item for item in manifest["query_order"] if item["name"] == "src_SourceFolder")
    staging_entry = next(item for item in manifest["query_order"] if item["name"] == "stg_SourceFiles")
    source = (POWER_QUERY_DIR / "src_SourceFolder.m").read_text(encoding="utf-8")
    staging = (POWER_QUERY_DIR / "stg_SourceFiles.m").read_text(encoding="utf-8")

    assert source_entry["dependencies"] == []
    assert "Excel.CurrentWorkbook" in source
    assert "Folder.Contents" in source
    assert "= cfg_Settings" not in source
    assert "= cfg_Plants" not in source
    assert not re.search(r"\b(?:fn_|stg_|dq_|fact_|agg_|rpt_)[A-Za-z0-9_]*\s*=", source)
    assert "src_SourceFolder" in staging_entry["dependencies"]
    assert "SourceAccess = src_SourceFolder" in staging
    assert "Folder.Contents(" not in staging
    assert "fn_DiscoverExpectedFiles(DirectContents, Plants)" in staging


def test_cr_d3_06_date_representation_contract_is_explicit_and_fail_closed() -> None:
    cases = json.loads(DATE_CASES.read_text(encoding="utf-8"))
    reader = (POWER_QUERY_DIR / "fn_ReadOperations.m").read_text(encoding="utf-8")
    names = {case["name"] for case in cases["cases"]}
    assert cases["supported_numeric_date_system"] == "1900"
    assert cases["native_status"] == "NOT RUN"
    assert "date_system_detection" in cases
    assert names == {
        "baseline-serial-46349", "native-date", "midnight-datetime", "datetime-with-time",
        "fractional-serial", "numeric-text", "invalid-text", "null-value",
        "non-monday-serial", "reserved-1900-leap-day-serial", "out-of-range-serial",
        "excel-1904-numeric-serial",
    }
    baseline = next(case for case in cases["cases"] if case["name"] == "baseline-serial-46349")
    assert baseline["raw_value"] == 46349
    assert baseline["expected_date"] == "2026-11-23"
    assert baseline["expected_code"] is None
    fractional = next(case for case in cases["cases"] if case["name"] == "fractional-serial")
    assert fractional["assertion_type"] == "executable"
    assert fractional["expected_code"] == "DATE_HAS_TIME"
    source_1904 = next(case for case in cases["cases"] if case["name"] == "excel-1904-numeric-serial")
    assert source_1904["assertion_type"] == "unsupported-input-contract"
    assert source_1904["contract_status"] == "UNSUPPORTED_SOURCE_DATE_SYSTEM"
    assert source_1904["executable"] is False
    assert "expected_code" not in source_1904
    serial_code = reader[reader.index("SerialCode ="):reader.index("SerialMessage =")]
    assert serial_code.index('else if Fractional then "DATE_HAS_TIME"') < serial_code.index('else if SerialDateTry[HasError] then "INVALID_TYPE"')
    serial_message = reader[reader.index("SerialMessage ="):reader.index("Normalized =")]
    assert serial_message.index("else if Fractional then") < serial_message.index("else if SerialDateTry[HasError] then")
    for token in ("SupportedExcelDateSystem", "Excel1900Origin", "MinimumExcelSerial", "MaximumExcelSerial", "Date.AddDays", "DATE_HAS_TIME", "NON_MONDAY_DATE", "ReservedSerial", "FiniteTry", "Number.Abs", "RowErrorMessages", "observed type", "List.Zip"):
        assert token in reader
    assert "Date1904" not in reader
    assert "Number.FromText" not in reader


def test_windows_preflight_is_a_non_com_first_gate() -> None:
    script = (REPOSITORY_ROOT / "scripts" / "preflight_d3a_windows.ps1").read_text(encoding="utf-8")
    assert "D3c-Windows-preflight" in script
    assert "ExcelCOM = \"NOT CHECKED BY DESIGN\"" in script
    assert "New-Object -ComObject" not in script
    assert "d3c-windows-preflight.json" in script


def test_formula_round_trip_comparison_contract_is_strict() -> None:
    module = FORMULA_MODULE.read_text(encoding="utf-8")
    script = FORMULA_TEST.read_text(encoding="utf-8")
    for token in ("Normalize-MFormulaText", "Compare-MFormulaText", "EXACT_MATCH", "NORMALIZED_MATCH", "FORMULA_MISMATCH", "StringComparison]::Ordinal", "`r`n", "`n"):
        assert token in module
    for token in ("identical-formula", "crlf-vs-lf", "missing-terminal-crlf", "missing-terminal-lf", "code-change", "case-change", "text-value-change", "numeric-value-change", "internal-space-change"):
        assert token in script
    assert ".Trim()" not in module
    assert "-replace" not in module


def test_formula_round_trip_is_used_by_builder_and_native_harness() -> None:
    builder = OPERATOR_SCRIPT.read_text(encoding="utf-8")
    harness = NATIVE_OPERATOR_SCRIPT.read_text(encoding="utf-8")
    workflow = (REPOSITORY_ROOT / ".github/workflows/d3a-runtime-readiness.yml").read_text(encoding="utf-8")
    for source in (builder, harness):
        assert "FormulaRoundTrip.psm1" in source
        assert "Compare-MFormulaText" in source
        assert "FORMULA_MISMATCH" in source
    assert harness.count("Assert-QueryFormulas") >= 7
    assert "test_formula_roundtrip.ps1" in workflow


def test_invalid_configuration_cases_are_separate_from_the_30_scenario_oracle() -> None:
    cases = json.loads(CONFIGURATION_CASES.read_text(encoding="utf-8"))["cases"]
    central = json.loads(EXPECTED_PATH.read_text(encoding="utf-8"))
    assert len(central) == 30
    assert len(cases) == 6
    assert not {case["name"] for case in cases} & {row["scenario"] for row in central}
    assert all(case["expected_status"] == "INVALID" for case in cases)
