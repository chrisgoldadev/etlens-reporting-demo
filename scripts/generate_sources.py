"""Generate deterministic ETLens synthetic source workbooks.

This is a development-time generator. It never writes to a default location:
the caller must provide an explicit output directory. Existing files are
preserved unless ``--force`` is supplied explicitly.
"""

from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path
from typing import Iterable, Mapping, Sequence

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo

EXPECTED_PLANTS = ("A", "B", "C")
EXPECTED_FILENAMES = {plant: f"plant-{plant.lower()}.xlsx" for plant in EXPECTED_PLANTS}
REQUIRED_HEADERS = ("WeekStart", "Plant", "PlannedUnits", "ProducedUnits", "ScrapUnits")
FIXED_METADATA_DATE = datetime(2026, 12, 20, 0, 0, 0)

BASELINE_ROWS: tuple[tuple[str, str, int, int, int], ...] = (
    ("2026-11-23", "A", 1000, 950, 30),
    ("2026-11-23", "B", 1000, 920, 25),
    ("2026-11-23", "C", 1000, 950, 35),
    ("2026-11-30", "A", 1000, 980, 28),
    ("2026-11-30", "B", 1000, 960, 27),
    ("2026-11-30", "C", 1000, 970, 30),
    ("2026-12-07", "A", 1000, 970, 25),
    ("2026-12-07", "B", 1000, 950, 28),
    ("2026-12-07", "C", 1000, 960, 27),
    ("2026-12-14", "A", 1000, 1020, 20),
    ("2026-12-14", "B", 1000, 980, 25),
    ("2026-12-14", "C", 1000, 1000, 25),
)

UPDATE_ROWS: tuple[tuple[str, str, int, int, int], ...] = BASELINE_ROWS + (
    ("2026-12-21", "A", 1000, 1000, 20),
    ("2026-12-21", "B", 1000, 960, 22),
    ("2026-12-21", "C", 1000, 1000, 20),
)


def _cell_value(header: str, value: object) -> object:
    if header == "WeekStart" and isinstance(value, str):
        return datetime.strptime(value, "%Y-%m-%d").date()
    return value


def write_workbook(
    path: Path,
    headers: Sequence[str],
    rows: Iterable[Mapping[str, object]],
    *,
    include_table: bool = True,
    table_name: str = "Operations",
) -> None:
    """Write one clean workbook without macros, links, or private metadata."""

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Operations"
    worksheet.append(list(headers))
    materialized_rows = list(rows)
    for row in materialized_rows:
        worksheet.append([_cell_value(header, row.get(header)) for header in headers])

    if "WeekStart" in headers:
        week_column = headers.index("WeekStart") + 1
        for row_number in range(2, len(materialized_rows) + 2):
            worksheet.cell(row=row_number, column=week_column).number_format = "yyyy-mm-dd"

    if include_table:
        end_row = len(materialized_rows) + 1
        end_column = len(headers)
        end_letter = worksheet.cell(row=1, column=end_column).column_letter
        table = Table(displayName=table_name, ref=f"A1:{end_letter}{end_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium4",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        worksheet.add_table(table)

    workbook.properties.creator = None
    workbook.properties.lastModifiedBy = None
    workbook.properties.title = None
    workbook.properties.subject = None
    workbook.properties.description = None
    workbook.properties.keywords = None
    workbook.properties.category = None
    workbook.properties.contentStatus = None
    workbook.properties.created = FIXED_METADATA_DATE
    workbook.properties.modified = FIXED_METADATA_DATE
    workbook.save(path)


def rows_for_plant(rows: Iterable[tuple[str, str, int, int, int]], plant: str) -> list[dict[str, object]]:
    return [
        dict(zip(REQUIRED_HEADERS, row))
        for row in rows
        if row[1] == plant
    ]


def generate_dataset(output_dir: Path, rows: Iterable[tuple[str, str, int, int, int]], *, force: bool) -> None:
    output_dir = output_dir.resolve()
    if output_dir.exists() and any(output_dir.iterdir()) and not force:
        raise FileExistsError(
            f"Refusing to overwrite non-empty directory {output_dir}; pass --force explicitly"
        )
    output_dir.mkdir(parents=True, exist_ok=True)
    for plant, filename in EXPECTED_FILENAMES.items():
        write_workbook(output_dir / filename, REQUIRED_HEADERS, rows_for_plant(rows, plant))


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, required=True, help="Explicit directory to receive the three XLSX files")
    parser.add_argument("--scenario", choices=("baseline", "update"), default="baseline")
    parser.add_argument("--force", action="store_true", help="Allow writing into a non-empty output directory")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    rows = BASELINE_ROWS if args.scenario == "baseline" else UPDATE_ROWS
    generate_dataset(args.output_dir, rows, force=args.force)
    print(f"Generated {args.scenario} source workbooks in {args.output_dir.resolve()}")


if __name__ == "__main__":
    main()
