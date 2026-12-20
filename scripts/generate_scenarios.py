"""Generate isolated D2 update and data-quality scenario workbooks."""

from __future__ import annotations

import argparse
import copy
import json
from datetime import datetime
from pathlib import Path
from typing import Callable

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo

from generate_sources import (
    BASELINE_ROWS,
    EXPECTED_PLANTS,
    REQUIRED_HEADERS,
    UPDATE_ROWS,
    rows_for_plant,
    write_workbook,
)

ScenarioFiles = dict[str, dict[str, object]]


def baseline_files() -> ScenarioFiles:
    return {
        plant: {"headers": list(REQUIRED_HEADERS), "rows": rows_for_plant(BASELINE_ROWS, plant), "table": True}
        for plant in EXPECTED_PLANTS
    }


def update_files() -> ScenarioFiles:
    return {
        plant: {"headers": list(REQUIRED_HEADERS), "rows": rows_for_plant(UPDATE_ROWS, plant), "table": True}
        for plant in EXPECTED_PLANTS
    }


def clone_files(files: ScenarioFiles) -> ScenarioFiles:
    return copy.deepcopy(files)


def rows_for(rows: tuple[tuple[str, str, int, int, int], ...], plant: str) -> list[dict[str, object]]:
    return rows_for_plant(rows, plant)


ZERO_DENOMINATOR_KPIS: dict[str, dict[str, object]] = {
    "S09A": {
        "plant": {
            "A": {"attainment": "N/A", "scrap_rate": "103/3920"},
            "B": {"attainment": "3810/4000", "scrap_rate": "105/3810"},
            "C": {"attainment": "3880/4000", "scrap_rate": "117/3880"},
        },
        "organization": {"attainment": "11610/8000", "scrap_rate": "325/11610"},
    },
    "S09B": {
        "plant": {
            "A": {"attainment": "N/A", "scrap_rate": "103/3920"},
            "B": {"attainment": "N/A", "scrap_rate": "105/3810"},
            "C": {"attainment": "N/A", "scrap_rate": "117/3880"},
        },
        "organization": {"attainment": "N/A", "scrap_rate": "325/11610"},
    },
    "S10A": {
        "plant": {
            "A": {"attainment": "0/4000", "scrap_rate": "N/A"},
            "B": {"attainment": "3810/4000", "scrap_rate": "105/3810"},
            "C": {"attainment": "3880/4000", "scrap_rate": "117/3880"},
        },
        "organization": {"attainment": "7690/12000", "scrap_rate": "222/7690"},
    },
    "S10B": {
        "plant": {
            "A": {"attainment": "0/4000", "scrap_rate": "N/A"},
            "B": {"attainment": "0/4000", "scrap_rate": "N/A"},
            "C": {"attainment": "0/4000", "scrap_rate": "N/A"},
        },
        "organization": {"attainment": "0/12000", "scrap_rate": "N/A"},
    },
}


def create_scenarios() -> list[dict[str, object]]:
    scenarios: list[dict[str, object]] = []

    def add(name: str, description: str, expected: dict[str, object], files: ScenarioFiles | None = None, extra: Callable[[Path], None] | None = None) -> None:
        scenarios.append({"name": name, "description": description, "expected": expected, "files": files, "extra": extra})

    add(
        "S01-baseline",
        "The untouched four-week baseline with three expected files and four rows per plant.",
        {
            "status": "VALID", "error_codes": [], "warning_codes": [], "info_codes": [], "rows": 12, "weeks": 4, "latest": "2026-12-14",
            "organization_totals": {
                "2026-11-23": {"planned": 3000, "produced": 2820, "scrap": 90, "good": 2730},
                "2026-11-30": {"planned": 3000, "produced": 2910, "scrap": 85, "good": 2825},
                "2026-12-07": {"planned": 3000, "produced": 2880, "scrap": 80, "good": 2800},
                "2026-12-14": {"planned": 3000, "produced": 3000, "scrap": 70, "good": 2930},
            },
        },
        baseline_files(),
    )
    add(
        "S02-update",
        "The baseline with one appended 2026-12-21 row in each existing source table.",
        {
            "status": "VALID", "error_codes": [], "warning_codes": [], "info_codes": [], "rows": 15, "weeks": 5, "latest": "2026-12-21",
            "organization_totals": {
                "2026-11-23": {"planned": 3000, "produced": 2820, "scrap": 90, "good": 2730},
                "2026-11-30": {"planned": 3000, "produced": 2910, "scrap": 85, "good": 2825},
                "2026-12-07": {"planned": 3000, "produced": 2880, "scrap": 80, "good": 2800},
                "2026-12-14": {"planned": 3000, "produced": 3000, "scrap": 70, "good": 2930},
                "2026-12-21": {"planned": 3000, "produced": 2960, "scrap": 62, "good": 2898},
            },
        },
        update_files(),
    )

    files = baseline_files(); files.pop("C")
    add("S03-missing-expected-file", "plant-c.xlsx is absent.", {"status": "INVALID", "error_codes": ["MISSING_EXPECTED_FILE"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["A"]["rows"].append(copy.deepcopy(files["A"]["rows"][-1]))
    add("S04-duplicate-business-key", "plant-a.xlsx repeats the 2026-12-14/A business key.", {"status": "INVALID", "error_codes": ["DUPLICATE_BUSINESS_KEY"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["B"]["headers"] = ["WeekStart", "Plant", "PlannedUnits", "ProducedUnits"]; files["B"]["rows"] = [{k: v for k, v in row.items() if k != "ScrapUnits"} for row in files["B"]["rows"]]
    add("S05-missing-required-column", "plant-b.xlsx has no ScrapUnits column.", {"status": "INVALID", "error_codes": ["MISSING_REQUIRED_COLUMN"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["A"]["rows"][0]["PlannedUnits"] = "1000"
    add("S06-invalid-type", "plant-a.xlsx stores PlannedUnits as text.", {"status": "INVALID", "error_codes": ["INVALID_TYPE"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["A"]["rows"][0]["ProducedUnits"] = -1; files["A"]["rows"][0]["ScrapUnits"] = -1
    add("S07-negative-production", "plant-a.xlsx contains a negative ProducedUnits value.", {"status": "INVALID", "error_codes": ["NEGATIVE_COUNT"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["A"]["rows"][0]["ScrapUnits"] = 999
    add("S08-scrap-greater-produced", "plant-a.xlsx contains ScrapUnits greater than ProducedUnits.", {"status": "INVALID", "error_codes": ["SCRAP_GREATER_THAN_PRODUCED"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files()
    for row in files["A"]["rows"]:
        row["PlannedUnits"] = 0
    add("S09A-zero-plan-plant", "Plant A has a zero plan while the organization still has a positive plan denominator.", {"status": "WARNING", "error_codes": [], "warning_codes": ["ZERO_PLAN"], "info_codes": [], "kpis": ZERO_DENOMINATOR_KPIS["S09A"]}, files)

    files = baseline_files()
    for config in files.values():
        for row in config["rows"]:
            row["PlannedUnits"] = 0
    add("S09B-zero-plan-organization", "Every plant has a zero plan; organization attainment is N/A while scrap rate remains calculable.", {"status": "WARNING", "error_codes": [], "warning_codes": ["ZERO_PLAN"], "info_codes": [], "kpis": ZERO_DENOMINATOR_KPIS["S09B"]}, files)

    files = baseline_files()
    for row in files["A"]["rows"]:
        row["ProducedUnits"] = 0
        row["ScrapUnits"] = 0
    add("S10A-zero-production-plant", "Plant A has zero production and zero scrap while the organization still has a positive production denominator.", {"status": "WARNING", "error_codes": [], "warning_codes": ["ZERO_PRODUCTION"], "info_codes": [], "kpis": ZERO_DENOMINATOR_KPIS["S10A"]}, files)

    files = baseline_files()
    for config in files.values():
        for row in config["rows"]:
            row["ProducedUnits"] = 0
            row["ScrapUnits"] = 0
    add("S10B-zero-production-organization", "Every plant has zero production and zero scrap; organization scrap rate is N/A while attainment remains calculable.", {"status": "WARNING", "error_codes": [], "warning_codes": ["ZERO_PRODUCTION"], "info_codes": [], "kpis": ZERO_DENOMINATOR_KPIS["S10B"]}, files)

    files = {
        plant: {"headers": list(REQUIRED_HEADERS), "rows": [row for row in rows_for(BASELINE_ROWS, plant) if row["WeekStart"] != "2026-12-07"], "table": True}
        for plant in EXPECTED_PLANTS
    }
    add("S11-missing-internal-week", "All three rows for 2026-12-07 are removed while earlier and later weeks remain.", {"status": "INVALID", "error_codes": ["MISSING_INTERNAL_WEEK"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["B"]["rows"][0]["Plant"] = "C"
    add("S12-plant-filename-mismatch", "plant-b.xlsx contains a known plant C row.", {"status": "INVALID", "error_codes": ["PLANT_FILENAME_MISMATCH"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["A"]["rows"][0]["WeekStart"] = "2026-12-15"
    add("S13-non-monday-date", "plant-a.xlsx contains a Tuesday WeekStart.", {"status": "INVALID", "error_codes": ["NON_MONDAY_DATE"], "warning_codes": [], "info_codes": []}, files)

    weighted_rows = (
        {"WeekStart": "2026-12-14", "Plant": "A", "PlannedUnits": 100, "ProducedUnits": 100, "ScrapUnits": 10},
        {"WeekStart": "2026-12-14", "Plant": "B", "PlannedUnits": 900, "ProducedUnits": 450, "ScrapUnits": 9},
        {"WeekStart": "2026-12-14", "Plant": "C", "PlannedUnits": 100, "ProducedUnits": 100, "ScrapUnits": 0},
    )
    files = {
        plant: {"headers": list(REQUIRED_HEADERS), "rows": [row for row in weighted_rows if row["Plant"] == plant], "table": True}
        for plant in EXPECTED_PLANTS
    }
    add("S14-weighted-aggregation", "An independent unequal-denominator fixture proving ratios of sums rather than plant-percentage averages.", {"status": "VALID", "error_codes": [], "warning_codes": [], "info_codes": [], "rows": 3, "weeks": 1, "latest": "2026-12-14", "organization_totals": {"2026-12-14": {"planned": 1100, "produced": 650, "scrap": 19, "good": 631, "attainment": "650/1100", "scrap_rate": "19/650"}}}, files)

    def corrupt(path: Path) -> None:
        (path / "data" / "plant-a.xlsx").write_bytes(b"not a valid xlsx zip archive")

    add("S15-corrupt-expected-xlsx", "plant-a.xlsx is intentionally not a ZIP/XLSX file; this is the documented corrupt-fixture exception.", {"status": "INVALID", "error_codes": ["CORRUPT_EXPECTED_WORKBOOK"], "warning_codes": [], "info_codes": []}, baseline_files(), corrupt)

    def ignored_files(path: Path) -> None:
        data_dir = path / "data"
        (data_dir / "notes.txt").write_text("Unrelated informational file.\n", encoding="utf-8")
        (data_dir / "~$plant-a.xlsx").write_bytes(b"Excel lock placeholder")
        (data_dir / "subfolder").mkdir(exist_ok=True)
        write_workbook(data_dir / "subfolder" / "plant-a.xlsx", REQUIRED_HEADERS, rows_for(BASELINE_ROWS, "A"))

    add("S16-unrelated-and-lock-files", "Valid baseline plus an unrelated file, a lock file, and a subfolder file that must not be discovered.", {"status": "VALID", "error_codes": [], "warning_codes": [], "info_codes": ["INFO_UNRELATED_FILE", "INFO_LOCK_FILE", "INFO_SUBFOLDER_IGNORED"], "rows": 12, "weeks": 4, "latest": "2026-12-14"}, baseline_files(), ignored_files)

    files = baseline_files(); files["A"]["rows"][0]["ProducedUnits"] = 950.5
    add("S17-fractional-production", "plant-a.xlsx contains a fractional ProducedUnits value.", {"status": "INVALID", "error_codes": ["FRACTIONAL_COUNT"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["A"]["table"] = False
    add("S18-missing-operations-table", "plant-a.xlsx has the expected cells but no native Operations table.", {"status": "INVALID", "error_codes": ["MISSING_OPERATIONS_TABLE"], "warning_codes": [], "info_codes": []}, files)

    files = {
        plant: {"headers": list(REQUIRED_HEADERS), "rows": [row for row in rows_for(BASELINE_ROWS, plant) if not (plant == "B" and row["WeekStart"] == "2026-12-14")], "table": True}
        for plant in EXPECTED_PLANTS
    }
    add("S19-missing-plant-week", "Plant B is missing only the latest 2026-12-14 row while the other plants remain.", {"status": "INVALID", "error_codes": ["MISSING_PLANT_WEEK"], "warning_codes": [], "info_codes": []}, files)

    files = baseline_files(); files["A"]["rows"][0]["ProducedUnits"] = None
    add("S20-null-value", "plant-a.xlsx contains a null ProducedUnits cell.", {"status": "INVALID", "error_codes": ["NULL_VALUE"], "warning_codes": [], "info_codes": []}, files)

    empty_files = {
        plant: {"headers": list(REQUIRED_HEADERS), "rows": [], "table": True}
        for plant in EXPECTED_PLANTS
    }
    add("S21-empty-dataset", "All expected Operations tables contain headers but no records.", {"status": "INVALID", "error_codes": ["EMPTY_DATASET"], "warning_codes": [], "info_codes": []}, empty_files)

    add("S22-invalid-folder-configuration", "The configured source directory is deliberately absent; no workbook is generated.", {"status": "INVALID", "error_codes": ["INVALID_FOLDER_CONFIGURATION"], "warning_codes": [], "info_codes": [], "input_subdirectory": "configured-folder-does-not-exist"}, None)

    files = baseline_files(); files["A"]["rows"][0]["Plant"] = "D"
    add("S23-unknown-plant", "plant-a.xlsx contains plant D, which is outside the configured A/B/C roster.", {"status": "INVALID", "error_codes": ["UNKNOWN_PLANT"], "warning_codes": [], "info_codes": []}, files)

    files = {
        plant: {
            "headers": ["ScrapUnits", "WeekStart", "Plant", "ProducedUnits", "PlannedUnits", "Notes"],
            "rows": [{**row, "Notes": "ignored extra column"} for row in rows_for(BASELINE_ROWS, plant)],
            "table": True,
        }
        for plant in EXPECTED_PLANTS
    }
    add("S24-extra-and-reordered-columns", "Required columns are reordered and a Notes column is added.", {"status": "VALID", "error_codes": [], "warning_codes": [], "info_codes": ["INFO_EXTRA_COLUMNS"], "rows": 12, "weeks": 4, "latest": "2026-12-14"}, files)

    files = baseline_files(); files["A"]["rows"][0]["WeekStart"] = datetime(2026, 11, 23, 9, 30)
    add("S25-weekstart-with-time", "plant-a.xlsx stores a WeekStart value with a non-midnight time component.", {"status": "INVALID", "error_codes": ["DATE_HAS_TIME"], "warning_codes": [], "info_codes": []}, files)

    def mixed_case_names(path: Path) -> None:
        names = {"A": "PLANT-A.XLSX", "B": "Plant-B.xlsx", "C": "plant-C.XLSX"}
        for plant, name in names.items():
            (path / "data" / f"plant-{plant.lower()}.xlsx").rename(path / "data" / name)

    add(
        "S26-mixed-case-filenames",
        "Expected source filenames use mixed casing and must still resolve case-insensitively.",
        {"status": "VALID", "error_codes": [], "warning_codes": [], "info_codes": [], "rows": 12, "weeks": 4, "latest": "2026-12-14"},
        baseline_files(),
        mixed_case_names,
    )

    add(
        "S27-case-insensitive-duplicate",
        "A Windows-portable filename-list fixture representing two source names that normalize to the same expected filename.",
        {
            "status": "INVALID",
            "error_codes": ["AMBIGUOUS_EXPECTED_FILE"],
            "warning_codes": [],
            "info_codes": [],
            "fixture_mode": "case_insensitive_names",
            "candidate_filenames": ["plant-a.xlsx", "PLANT-A.XLSX", "plant-b.xlsx", "plant-c.xlsx"],
        },
        None,
    )

    def inactive_offset_operations(path: Path) -> None:
        workbook_path = path / "data" / "plant-a.xlsx"
        workbook = load_workbook(workbook_path, data_only=False, read_only=False)
        try:
            source = workbook.active
            values = [[cell.value for cell in row] for row in source.iter_rows(min_row=1, max_row=5, min_col=1, max_col=5)]
            formats = [[cell.number_format for cell in row] for row in source.iter_rows(min_row=1, max_row=5, min_col=1, max_col=5)]
            for table_name in list(source.tables):
                del source.tables[table_name]
            source.title = "Summary"
            source.delete_rows(1, source.max_row)
            source["A1"] = "Active summary sheet"
            operations = workbook.create_sheet("Operations")
            for row_number, row in enumerate(values, start=3):
                for column_number, value in enumerate(row, start=2):
                    cell = operations.cell(row=row_number, column=column_number, value=value)
                    cell.number_format = formats[row_number - 3][column_number - 2]
            table = Table(displayName="Operations", ref="B3:F7")
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium4",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
            operations.add_table(table)
            workbook.active = 0
            workbook.save(workbook_path)
        finally:
            workbook.close()

    add(
        "S28-inactive-offset-operations",
        "plant-a.xlsx stores the Operations table on an inactive worksheet beginning at B3 rather than A1.",
        {"status": "VALID", "error_codes": [], "warning_codes": [], "info_codes": [], "rows": 12, "weeks": 4, "latest": "2026-12-14"},
        baseline_files(),
        inactive_offset_operations,
    )

    return scenarios


def write_scenario(root: Path, scenario: dict[str, object]) -> dict[str, object]:
    name = str(scenario["name"])
    directory = root / name
    data_dir = directory / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    files = scenario["files"]
    if files:
        for plant, config in files.items():
            write_workbook(
                data_dir / f"plant-{plant.lower()}.xlsx",
                config["headers"],
                config["rows"],
                include_table=bool(config["table"]),
            )
    extra = scenario["extra"]
    if extra:
        extra(directory)
    expected = dict(scenario["expected"])
    for code_key in ("error_codes", "warning_codes", "info_codes"):
        expected[code_key] = sorted(expected[code_key])
    expected["scenario"] = name
    expected["description"] = scenario["description"]
    (directory / "expected.json").write_text(json.dumps(expected, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    readme = "# " + name + "\n\n" + str(scenario["description"]) + "\n\n"
    readme += "## Expected result\n\n"
    readme += "- Status: **" + str(expected["status"]) + "**\n"
    readme += "- Error codes: " + (", ".join(expected["error_codes"]) or "none") + "\n"
    readme += "- Warning codes: " + (", ".join(expected["warning_codes"]) or "none") + "\n"
    readme += "- Info codes: " + (", ".join(expected["info_codes"]) or "none") + "\n\n"
    readme += "The `data/` folder is an isolated source set for D2 validation. Copy it into a temporary configured source folder; never copy scenario files over the repository baseline. Restore the baseline by removing the temporary folder and regenerating or copying `data/`.\n"
    if name == "S02-update":
        readme += "\nTo reproduce the update manually, copy the baseline workbooks, append the single 2026-12-21 record for A, B, and C to each existing `Operations` table, and restore by replacing the temporary files with the untouched baseline.\n"
    if name == "S15-corrupt-expected-xlsx":
        readme += "\nThe corrupt `plant-a.xlsx` bytes are intentional and are the only non-XLSX fixture in D2; they exercise the expected-workbook corruption diagnostic.\n"
    if name == "S22-invalid-folder-configuration":
        readme += "\nThis scenario intentionally has no `data/` folder. The expected input path is `configured-folder-does-not-exist`, which must fail closed as an invalid configuration.\n"
    if name == "S27-case-insensitive-duplicate":
        readme += "\nThis scenario is represented as a filename list instead of colliding files on disk. The test passes both names to the discovery normalizer so it remains runnable on Windows, where those paths cannot coexist.\n"
    if name == "S28-inactive-offset-operations":
        readme += "\nThe first workbook's `Operations` table is on an inactive worksheet and begins at B3. Discovery must search all worksheets and honor the table reference rather than assuming A1.\n"
    (directory / "README.md").write_text(readme, encoding="utf-8")
    return expected


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, required=True, help="Explicit directory to receive the isolated scenario fixtures")
    parser.add_argument("--force", action="store_true", help="Allow generation when the scenario directory is non-empty")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    root = args.output_dir.resolve()
    if root.exists() and any(root.iterdir()) and not args.force:
        raise SystemExit(f"Refusing to overwrite non-empty directory {root}; pass --force explicitly")
    root.mkdir(parents=True, exist_ok=True)
    expected = [write_scenario(root, scenario) for scenario in create_scenarios()]
    (root / "README.md").write_text(
        "# D2 scenario fixtures\n\n"
        "Each scenario is isolated in its own folder and contains a README, machine-readable `expected.json`, and, where applicable, a `data/` source set.\n\n"
        "Use the scenario `data/` directory as a temporary configured source folder. The repository `data/` baseline is never modified by scenario tests. S01 is the baseline; S02 is the five-week append update; S03-S28 cover the approved negative, warning, and robustness cases. S15 is intentionally corrupt and is documented as an exception.\n",
        encoding="utf-8",
    )
    print(f"Generated {len(expected)} isolated D2 scenarios in {root}")


if __name__ == "__main__":
    main()
