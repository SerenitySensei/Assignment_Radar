from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import load_workbook

from database import clean, connect, init_db, normalize_assignment, normalize_header, now_iso


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Importera uppdragslogg till SQLite.")
    parser.add_argument("file", help="Sökväg till .xlsx-filen")
    parser.add_argument("--sheet", default="Leads", help="Fliknamn att importera. Standard: Leads")
    parser.add_argument("--replace", action="store_true", help="Rensa databasen före import.")
    return parser.parse_args()


REQUIRED_HEADERS = {"datum", "kund organisation", "uppdrag roll"}


def header_score(values: list[object]) -> int:
    normalized = {normalize_header(value) for value in values if clean(value)}
    return sum(1 for header in REQUIRED_HEADERS if header in normalized)


def find_header_row(sheet) -> int:
    best_row = 1
    best_score = -1
    for row_number, row in enumerate(sheet.iter_rows(values_only=True), start=1):
        score = header_score(list(row))
        if score > best_score:
            best_row = row_number
            best_score = score
        if score == len(REQUIRED_HEADERS):
            return row_number
    return best_row


def sheet_to_rows(path: Path, preferred_sheet: str) -> tuple[str, list[dict[str, object]]]:
    workbook = load_workbook(path, data_only=True)
    sheet_name = preferred_sheet if preferred_sheet in workbook.sheetnames else workbook.sheetnames[0]
    sheet = workbook[sheet_name]
    header_row = find_header_row(sheet)
    headers = [clean(cell.value) for cell in sheet[header_row]]
    rows: list[dict[str, object]] = []

    for row in sheet.iter_rows(min_row=header_row + 1, values_only=True):
        record = {
            headers[index] or f"Kolumn {index + 1}": value
            for index, value in enumerate(row)
            if index < len(headers)
        }
        if any(clean(value) for value in record.values()):
            rows.append(record)

    return sheet_name, rows


def import_file(path: Path, preferred_sheet: str = "Leads", replace: bool = False) -> dict[str, object]:
    init_db()
    sheet_name, rows = sheet_to_rows(path, preferred_sheet)

    with connect() as db:
        if replace:
            db.execute("DELETE FROM imports")

        cursor = db.execute(
            "INSERT INTO imports (source_name, sheet_name, imported_at, row_count) VALUES (?, ?, ?, ?)",
            (path.name, sheet_name, now_iso(), len(rows)),
        )
        import_id = int(cursor.lastrowid)

        for offset, row in enumerate(rows, start=2):
            assignment = normalize_assignment(row, offset, import_id, sheet_name)
            cursor = db.execute(
                """
                INSERT INTO assignments (
                  import_id, source_row, customer, role, status, next_step, comment,
                  source_url, assignment_date, tipped_by, raw_json, created_at, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    assignment["import_id"],
                    assignment["source_row"],
                    assignment["customer"],
                    assignment["role"],
                    assignment["status"],
                    assignment["next_step"],
                    assignment["comment"],
                    assignment["source_url"],
                    assignment["assignment_date"],
                    assignment["tipped_by"],
                    assignment["raw_json"],
                    assignment["created_at"],
                    assignment["updated_at"],
                ),
            )
            assignment_id = int(cursor.lastrowid)
            db.execute(
                "INSERT INTO status_history (assignment_id, old_status, new_status, changed_at, note) VALUES (?, ?, ?, ?, ?)",
                (assignment_id, None, assignment["status"], now_iso(), f"Importerad från fliken {sheet_name}"),
            )
            db.executemany(
                """
                INSERT INTO assignment_fields (assignment_id, field_name, field_value, normalized_name)
                VALUES (?, ?, ?, ?)
                """,
                [
                    (assignment_id, key, value, normalize_header(key))
                    for key, value in assignment["raw"].items()
                ],
            )

    return {"source": path.name, "sheet": sheet_name, "rows": len(rows), "importId": import_id}


def main() -> None:
    args = parse_args()
    result = import_file(Path(args.file), preferred_sheet=args.sheet, replace=args.replace)
    print(f"Importerade {result['rows']} rader från {result['source']} / {result['sheet']}")


if __name__ == "__main__":
    main()
