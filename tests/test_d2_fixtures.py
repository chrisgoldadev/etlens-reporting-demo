from __future__ import annotations

import hashlib
import json
import subprocess
import sys
from datetime import date, datetime, time
from fractions import Fraction
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

import pytest
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils.exceptions import InvalidFileException


REPOSITORY_ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = REPOSITORY_ROOT / "data"
SCENARIOS_DIR = REPOSITORY_ROOT / "scenarios"
EXPECTED_PATH = REPOSITORY_ROOT / "tests" / "expected_results.json"
EXPECTED_FILENAMES = {"A": "plant-a.xlsx", "B": "plant-b.xlsx", "C": "plant-c.xlsx"}
REQUIRED_HEADERS = ("WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits")
EXPECTED_PLANTS = frozenset(EXPECTED_FILENAMES)


def load_expected() -> list[dict[str, object]]:
    return json.loads(EXPECTED_PATH.read_text(encoding="utf-8"))


def discover_expected_names(names: list[str]) -> tuple[dict[str, str], set[str]]:
    expected_by_normalized = {filename.casefold(): plant for plant, filename in EXPECTED_FILENAMES.items()}
    matches: dict[str, str] = {}
    duplicates: set[str] = set()
    for name in names:
        normalized = name.casefold()
        if normalized not in expected_by_normalized:
            continue
        if normalized in matches:
            duplicates.add(normalized)
        else:
            matches[normalized] = name
    return {expected_by_normalized[key]: name for key, name in matches.items()}, duplicates


def _normalize_week(value: object) -> tuple[str | None, str | None]:
    if value is None:
        return None, "NULL_VALUE"
    if isinstance(value, datetime):
        if value.time() != time.min:
            return None, "DATE_HAS_TIME"
        value = value.date()
    if not isinstance(value, date):
        return None, "INVALID_TYPE"
    if value.weekday() != 0:
        return value.isoformat(), "NON_MONDAY_DATE"
    return value.isoformat(), None


def _normalize_count(value: object) -> tuple[int | float | None, str | None]:
    if value is None:
        return None, "NULL_VALUE"
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None, "INVALID_TYPE"
    if isinstance(value, float) and not value.is_integer():
        return value, "FRACTIONAL_COUNT"
    if value < 0:
        return value, "NEGATIVE_COUNT"
    return int(value), None


def _read_operations(path: Path) -> tuple[list[dict[str, object]], set[str], bool, set[str]]:
    try:
        workbook = load_workbook(path, data_only=False, read_only=False)
    except (BadZipFile, InvalidFileException, OSError):
        return [], {"CORRUPT_EXPECTED_WORKBOOK"}, False, set()
    try:
        table_matches = [(worksheet, worksheet.tables["Operations"]) for worksheet in workbook.worksheets if "Operations" in worksheet.tables]
        if not table_matches:
            return [], {"MISSING_OPERATIONS_TABLE"}, False, set()
        if len(table_matches) > 1:
            return [], {"AMBIGUOUS_OPERATIONS_TABLE"}, False, set()
        worksheet, table = table_matches[0]
        min_col, min_row, max_col, max_row = range_boundaries(table.ref)
        table_rows = list(worksheet.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col))
        if not table_rows:
            return [], {"EMPTY_DATASET"}, False, set()
        headers = [cell.value for cell in table_rows[0]]
        missing = set(REQUIRED_HEADERS) - set(headers)
        if missing:
            return [], {"MISSING_REQUIRED_COLUMN"}, False, set()
        info_codes = {"INFO_EXTRA_COLUMNS"} if set(headers) - set(REQUIRED_HEADERS) else set()
        rows: list[dict[str, object]] = []
        errors: set[str] = set()
        for cells in table_rows[1:]:
            raw = {str(header): cell.value for header, cell in zip(headers, cells)}
            week, week_error = _normalize_week(raw.get("WeekStart"))
            plant = raw.get("Plant")
            planned, planned_error = _normalize_count(raw.get("PlannedUnits"))
            produced, produced_error = _normalize_count(raw.get("ProducedUnits"))
            scrap, scrap_error = _normalize_count(raw.get("ScrapUnits"))
            for error in (week_error, planned_error, produced_error, scrap_error):
                if error:
                    errors.add(error)
            if not isinstance(plant, str):
                errors.add("INVALID_TYPE")
            elif plant not in EXPECTED_PLANTS:
                errors.add("UNKNOWN_PLANT")
            rows.append({"WeekStart": week, "Plant": plant, "PlannedUnits": planned, "ProducedUnits": produced, "ScrapUnits": scrap})
            if produced is not None and scrap is not None and scrap > produced:
                errors.add("SCRAP_GREATER_THAN_PRODUCED")
        if not rows:
            errors.add("EMPTY_DATASET")
        return rows, errors, True, info_codes
    finally:
        workbook.close()


def evaluate_folder(folder: Path) -> dict[str, object]:
    if not folder.exists() or not folder.is_dir():
        return {"status": "INVALID", "error_codes": ["INVALID_FOLDER_CONFIGURATION"], "warning_codes": [], "info_codes": [], "rows": []}

    info_codes: set[str] = set()
    root_files = [path for path in folder.iterdir() if path.is_file()]
    if any(path.is_dir() for path in folder.iterdir()):
        info_codes.add("INFO_SUBFOLDER_IGNORED")
    discovered, ambiguous = discover_expected_names([path.name for path in root_files if not path.name.startswith("~$")])
    for path in root_files:
        if path.name.startswith("~$"):
            info_codes.add("INFO_LOCK_FILE")
        elif path.name.casefold() not in {filename.casefold() for filename in EXPECTED_FILENAMES.values()}:
            info_codes.add("INFO_UNRELATED_FILE")

    if ambiguous:
        return {"status": "INVALID", "error_codes": ["AMBIGUOUS_EXPECTED_FILE"], "warning_codes": [], "info_codes": sorted(info_codes), "rows": []}
    missing = set(EXPECTED_FILENAMES) - set(discovered)
    if missing:
        return {"status": "INVALID", "error_codes": ["MISSING_EXPECTED_FILE"], "warning_codes": [], "info_codes": sorted(info_codes), "rows": []}

    all_rows: list[dict[str, object]] = []
    errors: set[str] = set()
    for plant in EXPECTED_FILENAMES:
        filename = discovered[plant]
        rows, file_errors, has_table, file_info_codes = _read_operations(folder / filename)
        errors.update(file_errors)
        info_codes.update(file_info_codes)
        for row in rows:
            row["source_file"] = filename
            if row.get("Plant") in EXPECTED_PLANTS and row.get("Plant") != plant:
                errors.add("PLANT_FILENAME_MISMATCH")
        all_rows.extend(rows)
    if errors:
        return {"status": "INVALID", "error_codes": sorted(errors), "warning_codes": [], "info_codes": sorted(info_codes), "rows": all_rows}
    if not all_rows:
        return {"status": "INVALID", "error_codes": ["EMPTY_DATASET"], "warning_codes": [], "info_codes": sorted(info_codes), "rows": []}

    keys = [(row["WeekStart"], row["Plant"]) for row in all_rows]
    if len(keys) != len(set(keys)):
        errors.add("DUPLICATE_BUSINESS_KEY")
    valid_weeks = sorted({row["WeekStart"] for row in all_rows if row["WeekStart"] is not None})
    if valid_weeks:
        expected_weeks = {date.fromisoformat(valid_weeks[0])}
        current = date.fromisoformat(valid_weeks[0])
        end = date.fromisoformat(valid_weeks[-1])
        while current < end:
            current = current.fromordinal(current.toordinal() + 7)
            expected_weeks.add(current)
        observed_weeks = {date.fromisoformat(week) for week in valid_weeks}
        if expected_weeks - observed_weeks:
            errors.add("MISSING_INTERNAL_WEEK")
        observed_pairs = {(row["WeekStart"], row["Plant"]) for row in all_rows}
        for week in observed_weeks:
            for plant in EXPECTED_PLANTS:
                if (week.isoformat(), plant) not in observed_pairs:
                    errors.add("MISSING_PLANT_WEEK")
    if errors:
        return {"status": "INVALID", "error_codes": sorted(errors), "warning_codes": [], "info_codes": sorted(info_codes), "rows": all_rows}

    warning_codes: set[str] = set()
    if any(row["PlannedUnits"] == 0 for row in all_rows):
        warning_codes.add("ZERO_PLAN")
    if any(row["ProducedUnits"] == 0 for row in all_rows):
        warning_codes.add("ZERO_PRODUCTION")
    status = "WARNING" if warning_codes else "VALID"
    return {
        "status": status,
        "error_codes": [],
        "warning_codes": sorted(warning_codes),
        "info_codes": sorted(info_codes),
        "rows": all_rows,
        "weeks": len(valid_weeks),
        "latest": valid_weeks[-1],
    }


def organization_totals(rows: list[dict[str, object]]) -> dict[str, dict[str, int]]:
    totals: dict[str, dict[str, int]] = {}
    for row in rows:
        week = row["WeekStart"]
        if week is None:
            continue
        current = totals.setdefault(week, {"planned": 0, "produced": 0, "scrap": 0, "good": 0})
        current["planned"] += int(row["PlannedUnits"])
        current["produced"] += int(row["ProducedUnits"])
        current["scrap"] += int(row["ScrapUnits"])
        current["good"] += int(row["ProducedUnits"]) - int(row["ScrapUnits"])
    return totals


def _ratio_or_na(numerator: int, denominator: int) -> str:
    return "N/A" if denominator == 0 else f"{numerator}/{denominator}"


def kpi_values(rows: list[dict[str, object]]) -> dict[str, object]:
    by_plant: dict[str, list[dict[str, object]]] = {plant: [] for plant in EXPECTED_PLANTS}
    for row in rows:
        if row["Plant"] in by_plant:
            by_plant[row["Plant"]].append(row)

    def metrics(plant_rows: list[dict[str, object]]) -> dict[str, str]:
        planned = sum(int(row["PlannedUnits"]) for row in plant_rows)
        produced = sum(int(row["ProducedUnits"]) for row in plant_rows)
        scrap = sum(int(row["ScrapUnits"]) for row in plant_rows)
        return {"attainment": _ratio_or_na(produced, planned), "scrap_rate": _ratio_or_na(scrap, produced)}

    return {
        "plant": {plant: metrics(plant_rows) for plant, plant_rows in sorted(by_plant.items())},
        "organization": metrics(rows),
    }


def file_hashes(directory: Path) -> dict[str, str]:
    return {path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in sorted(directory.glob("*.xlsx"))}


def iter_scenario_workbooks() -> list[Path]:
    corrupt_path = (SCENARIOS_DIR / "S15-corrupt-expected-xlsx" / "data" / "plant-a.xlsx").resolve()
    return sorted(
        path
        for path in SCENARIOS_DIR.rglob("*")
        if path.is_file()
        and path.suffix.casefold() == ".xlsx"
        and not path.name.startswith("~$")
        and path.resolve() != corrupt_path
    )


def test_baseline_workbooks_have_native_operations_tables_and_safe_cells() -> None:
    assert {path.name for path in DATA_DIR.glob("*.xlsx")} == set(EXPECTED_FILENAMES.values())
    for plant, filename in EXPECTED_FILENAMES.items():
        path = DATA_DIR / filename
        workbook = load_workbook(path, data_only=False, read_only=False)
        try:
            assert workbook.vba_archive is None
            assert not workbook._external_links
            worksheet = workbook.active
            assert set(worksheet.tables) == {"Operations"}
            table = worksheet.tables["Operations"]
            assert table.ref == "A1:E5"
            rows = list(worksheet.iter_rows(min_row=2, max_row=5, min_col=1, max_col=5))
            assert len(rows) == 4
            for cells in rows:
                assert isinstance(cells[0].value, datetime)
                assert cells[0].value.time() == time.min
                assert cells[0].number_format == "yyyy-mm-dd"
                assert cells[1].value == plant
                for cell in cells[2:]:
                    assert isinstance(cell.value, int) and not isinstance(cell.value, bool)
                for cell in cells:
                    assert cell.hyperlink is None
                    if isinstance(cell.value, str):
                        assert not any(token in cell.value for token in ("/workspace", "C:\\", "file://"))
        finally:
            workbook.close()


def test_baseline_and_update_oracles_match_independent_expected_results() -> None:
    expected_by_name = {item["scenario"]: item for item in load_expected()}
    for scenario_name in ("S01-baseline", "S02-update"):
        actual = evaluate_folder(SCENARIOS_DIR / scenario_name / "data")
        expected = expected_by_name[scenario_name]
        assert actual["status"] == expected["status"]
        assert actual["error_codes"] == expected["error_codes"]
        assert actual["warning_codes"] == expected["warning_codes"]
        assert actual["rows"] and len(actual["rows"]) == expected["rows"]
        assert actual["weeks"] == expected["weeks"]
        assert actual["latest"] == expected["latest"]
        assert organization_totals(actual["rows"]) == expected["organization_totals"]


def test_all_scenarios_match_machine_readable_status_and_diagnostics() -> None:
    for expected in load_expected():
        scenario_dir = SCENARIOS_DIR / expected["scenario"]
        if expected.get("fixture_mode") == "case_insensitive_names":
            discovered, ambiguous = discover_expected_names(expected["candidate_filenames"])
            actual = {
                "status": "INVALID" if ambiguous else "VALID",
                "error_codes": ["AMBIGUOUS_EXPECTED_FILE"] if ambiguous else [],
                "warning_codes": [],
                "info_codes": [],
            }
        else:
            input_dir = scenario_dir / expected.get("input_subdirectory", "data")
            actual = evaluate_folder(input_dir)
        for key in ("status", "error_codes", "warning_codes", "info_codes"):
            assert actual[key] == expected[key], f"{expected['scenario']} {key}"
        if expected.get("fixture_mode") == "case_insensitive_names":
            continue
        if "rows" in expected:
            assert len(actual["rows"]) == expected["rows"]
            assert actual["weeks"] == expected["weeks"]
            assert actual["latest"] == expected["latest"]
        if "organization_totals" in expected:
            assert organization_totals(actual["rows"]) == {
                week: {key: value for key, value in totals.items() if key in {"planned", "produced", "scrap", "good"}}
                for week, totals in expected["organization_totals"].items()
            }


def test_weighted_aggregation_uses_ratios_of_sums() -> None:
    actual = evaluate_folder(SCENARIOS_DIR / "S14-weighted-aggregation" / "data")
    totals = organization_totals(actual["rows"])["2026-12-14"]
    assert Fraction(totals["produced"], totals["planned"]) == Fraction(650, 1100)
    assert Fraction(totals["scrap"], totals["produced"]) == Fraction(19, 650)
    assert Fraction(650, 1100) != (Fraction(100, 100) + Fraction(450, 900) + Fraction(100, 100)) / 3
    assert Fraction(19, 650) != (Fraction(10, 100) + Fraction(9, 450) + Fraction(0, 100)) / 3


def test_zero_denominator_kpis_match_independent_expected_values() -> None:
    expected_by_name = {item["scenario"]: item for item in load_expected()}
    for scenario in ("S09A-zero-plan-plant", "S09B-zero-plan-organization", "S10A-zero-production-plant", "S10B-zero-production-organization"):
        actual = evaluate_folder(SCENARIOS_DIR / scenario / "data")
        assert actual["status"] == "WARNING"
        assert kpi_values(actual["rows"]) == expected_by_name[scenario]["kpis"]

    s09a = kpi_values(evaluate_folder(SCENARIOS_DIR / "S09A-zero-plan-plant" / "data")["rows"])
    assert s09a["plant"]["A"]["attainment"] == "N/A"
    assert s09a["plant"]["A"]["scrap_rate"] != "N/A"
    assert s09a["organization"]["attainment"] != "N/A"
    assert s09a["organization"]["scrap_rate"] != "N/A"

    s10a = kpi_values(evaluate_folder(SCENARIOS_DIR / "S10A-zero-production-plant" / "data")["rows"])
    assert s10a["plant"]["A"]["attainment"] != "N/A"
    assert s10a["plant"]["A"]["scrap_rate"] == "N/A"
    assert s10a["organization"]["attainment"] != "N/A"
    assert s10a["organization"]["scrap_rate"] != "N/A"


def test_generator_matches_repository_baseline_and_refuses_implicit_overwrite() -> None:
    baseline_hashes = file_hashes(DATA_DIR)
    with TemporaryDirectory() as temporary:
        output = Path(temporary) / "generated"
        subprocess.run(
            [sys.executable, "scripts/generate_sources.py", "--output-dir", str(output), "--scenario", "baseline"],
            cwd=REPOSITORY_ROOT,
            check=True,
        )
        generated = evaluate_folder(output)
        repository = evaluate_folder(DATA_DIR)
        assert generated["status"] == repository["status"] == "VALID"
        assert generated["rows"] == repository["rows"]
        assert organization_totals(generated["rows"]) == organization_totals(repository["rows"])
        update_output = Path(temporary) / "generated-update"
        subprocess.run(
            [sys.executable, "scripts/generate_sources.py", "--output-dir", str(update_output), "--scenario", "update"],
            cwd=REPOSITORY_ROOT,
            check=True,
        )
        generated_update = evaluate_folder(update_output)
        scenario_update = evaluate_folder(SCENARIOS_DIR / "S02-update" / "data")
        assert generated_update["status"] == scenario_update["status"] == "VALID"
        assert generated_update["rows"] == scenario_update["rows"]
        assert organization_totals(generated_update["rows"]) == organization_totals(scenario_update["rows"])
        marker_dir = Path(temporary) / "non-empty"
        marker_dir.mkdir()
        marker = marker_dir / "keep.txt"
        marker.write_text("user data", encoding="utf-8")
        result = subprocess.run(
            [sys.executable, "scripts/generate_sources.py", "--output-dir", str(marker_dir), "--scenario", "baseline"],
            cwd=REPOSITORY_ROOT,
            text=True,
            capture_output=True,
        )
        assert result.returncode != 0
        assert marker.read_text(encoding="utf-8") == "user data"


def test_scenario_generator_isolated_from_repository_and_requires_output_dir() -> None:
    before_status = subprocess.run(["git", "status", "--porcelain"], cwd=REPOSITORY_ROOT, check=True, text=True, capture_output=True).stdout
    before_oracle = EXPECTED_PATH.read_bytes()
    missing_output_dir = subprocess.run(
        [sys.executable, "scripts/generate_scenarios.py"],
        cwd=REPOSITORY_ROOT,
        text=True,
        capture_output=True,
    )
    assert missing_output_dir.returncode != 0
    with TemporaryDirectory() as temporary:
        output = Path(temporary) / "scenarios"
        subprocess.run(
            [sys.executable, "scripts/generate_scenarios.py", "--output-dir", str(output)],
            cwd=REPOSITORY_ROOT,
            check=True,
        )
        assert (output / "S28-inactive-offset-operations" / "data" / "plant-a.xlsx").is_file()
    after_status = subprocess.run(["git", "status", "--porcelain"], cwd=REPOSITORY_ROOT, check=True, text=True, capture_output=True).stdout
    assert after_status == before_status
    assert EXPECTED_PATH.read_bytes() == before_oracle


def test_case_insensitive_discovery_and_windows_portable_duplicate_model() -> None:
    mixed = evaluate_folder(SCENARIOS_DIR / "S26-mixed-case-filenames" / "data")
    assert mixed["status"] == "VALID"
    assert mixed["rows"] and len(mixed["rows"]) == 12
    names = ["plant-a.xlsx", "PLANT-A.XLSX", "plant-b.xlsx", "plant-c.xlsx"]
    discovered, duplicates = discover_expected_names(names)
    assert discovered["A"] == "plant-a.xlsx"
    assert "plant-a.xlsx" in duplicates


def test_operations_table_discovery_ignores_active_sheet_and_a1_assumptions() -> None:
    path = SCENARIOS_DIR / "S28-inactive-offset-operations" / "data" / "plant-a.xlsx"
    workbook = load_workbook(path, data_only=False, read_only=False)
    try:
        assert workbook.active.title == "Summary"
        assert workbook["Operations"].tables["Operations"].ref == "B3:F7"
    finally:
        workbook.close()
    actual = evaluate_folder(path.parent)
    assert actual["status"] == "VALID"


def test_scenario_evaluation_does_not_modify_baseline() -> None:
    before = file_hashes(DATA_DIR)
    for expected in load_expected():
        evaluate_folder(SCENARIOS_DIR / expected["scenario"] / expected.get("input_subdirectory", "data"))
    assert file_hashes(DATA_DIR) == before


def test_corrupt_fixture_is_documented_and_only_intentional_non_xlsx() -> None:
    corrupt_path = SCENARIOS_DIR / "S15-corrupt-expected-xlsx" / "data" / "plant-a.xlsx"
    with pytest.raises((BadZipFile, InvalidFileException, OSError)):
        load_workbook(corrupt_path, data_only=False, read_only=False)
    assert any(path.parent.name == "subfolder" for path in iter_scenario_workbooks())
    assert any(path.name == "PLANT-A.XLSX" for path in iter_scenario_workbooks())
    for path in iter_scenario_workbooks():
        workbook = load_workbook(path, data_only=False, read_only=False)
        workbook.close()


def test_scenario_workbooks_have_no_macros_links_or_private_paths() -> None:
    for path in iter_scenario_workbooks():
        workbook = load_workbook(path, data_only=False, read_only=False)
        try:
            assert workbook.vba_archive is None
            assert not workbook._external_links
            for worksheet in workbook.worksheets:
                for row in worksheet.iter_rows():
                    for cell in row:
                        assert cell.hyperlink is None
                        if isinstance(cell.value, str):
                            assert not any(token in cell.value for token in ("/workspace", "C:\\", "file://", "employer", "client"))
        finally:
            workbook.close()


def test_scenario_metadata_and_readmes_are_present() -> None:
    expected = {item["scenario"] for item in load_expected()}
    actual = {path.name for path in SCENARIOS_DIR.iterdir() if path.is_dir()}
    assert actual == expected
    for name in expected:
        assert (SCENARIOS_DIR / name / "README.md").is_file()
        assert (SCENARIOS_DIR / name / "expected.json").is_file()


def test_each_expected_json_matches_the_central_oracle() -> None:
    central = {item["scenario"]: item for item in load_expected()}
    scenario_files = {path.parent.name: path for path in SCENARIOS_DIR.glob("*/expected.json")}
    assert set(scenario_files) == set(central)
    for scenario, path in scenario_files.items():
        assert json.loads(path.read_text(encoding="utf-8")) == central[scenario]
