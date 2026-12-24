import argparse
import csv
import re
import sqlite3
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter


def safe_sheet_name(name: str, used_names: set[str]) -> str:
    name = re.sub(r"[\\/*?:\[\]]", "_", name).strip("'")[:31] or "Sheet"

    result = name
    index = 2
    while result.lower() in used_names:
        suffix = f"_{index}"
        result = f"{name[:31 - len(suffix)]}{suffix}"
        index += 1

    used_names.add(result.lower())
    return result


def export_database(database: Path, output_directory: Path) -> None:
    if not database.is_file():
        raise FileNotFoundError(f"Database not found: {database}")

    output_directory.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(database)
    connection.row_factory = sqlite3.Row

    try:
        tables = [
            row["name"]
            for row in connection.execute(
                """
                SELECT name
                FROM sqlite_master
                WHERE type = 'table'
                  AND name NOT LIKE 'sqlite_%'
                ORDER BY name
                """
            )
        ]

        workbook = Workbook()
        workbook.remove(workbook.active)
        used_sheet_names: set[str] = set()

        for table_name in tables:
            cursor = connection.execute(
                f'SELECT * FROM "{table_name.replace(chr(34), chr(34) * 2)}"'
            )
            column_names = [description[0] for description in cursor.description]

            csv_path = output_directory / f"{table_name}.csv"
            with csv_path.open("w", newline="", encoding="utf-8-sig") as csv_file:
                writer = csv.writer(csv_file)
                writer.writerow(column_names)
                writer.writerows(cursor.fetchall())

            cursor = connection.execute(
                f'SELECT * FROM "{table_name.replace(chr(34), chr(34) * 2)}"'
            )

            sheet_name = safe_sheet_name(table_name, used_sheet_names)
            worksheet = workbook.create_sheet(sheet_name)
            worksheet.append(column_names)

            for row in cursor:
                worksheet.append([row[column] for column in column_names])

            for column_index, column_name in enumerate(column_names, start=1):
                max_length = len(str(column_name))
                worksheet.column_dimensions[
                    get_column_letter(column_index)
                ].width = min(max(max_length + 2, 12), 50)

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

        workbook.save(output_directory / f"{database.stem}.xlsx")
    finally:
        connection.close()

    print(f"Exported {len(tables)} table(s) to {output_directory}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Export SQLite tables to CSV and Excel."
    )
    parser.add_argument("database", nargs="?", default="IPLTest.db")
    parser.add_argument(
        "-o",
        "--output",
        default="exported",
        help="Output directory (default: exported)",
    )
    args = parser.parse_args()

    export_database(Path(args.database), Path(args.output))