from __future__ import annotations

import json
import re
import sqlite3
import unicodedata
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

DB_PATH = Path(__file__).parent / "data" / "assignment_radar.sqlite"


def connect() -> sqlite3.Connection:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def init_db() -> None:
    with connect() as db:
        db.executescript(
            """
            CREATE TABLE IF NOT EXISTS imports (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              source_name TEXT NOT NULL,
              sheet_name TEXT NOT NULL,
              imported_at TEXT NOT NULL,
              row_count INTEGER NOT NULL DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS assignments (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              import_id INTEGER NOT NULL REFERENCES imports(id) ON DELETE CASCADE,
              source_row INTEGER NOT NULL,
              customer TEXT,
              role TEXT,
              status TEXT NOT NULL DEFAULT 'Inbox',
              next_step TEXT,
              comment TEXT,
              source_url TEXT,
              folder_path TEXT,
              assignment_date TEXT,
              tipped_by TEXT,
              raw_json TEXT NOT NULL,
              created_at TEXT NOT NULL,
              updated_at TEXT NOT NULL,
              UNIQUE(import_id, source_row)
            );

            CREATE TABLE IF NOT EXISTS assignment_fields (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              assignment_id INTEGER NOT NULL REFERENCES assignments(id) ON DELETE CASCADE,
              field_name TEXT NOT NULL,
              field_value TEXT,
              normalized_name TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS status_history (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              assignment_id INTEGER NOT NULL REFERENCES assignments(id) ON DELETE CASCADE,
              old_status TEXT,
              new_status TEXT NOT NULL,
              changed_at TEXT NOT NULL,
              note TEXT
            );
            """
        )
        existing_columns = {
            row["name"]
            for row in db.execute("PRAGMA table_info(assignments)").fetchall()
        }
        if "folder_path" not in existing_columns:
            db.execute("ALTER TABLE assignments ADD COLUMN folder_path TEXT")


def normalize_header(value: Any) -> str:
    text = str(value or "").strip().lower()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(character for character in text if not unicodedata.combining(character))
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def clean(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    return str(value).strip()


def find_value(row: dict[str, Any], *patterns: str) -> str:
    normalized = {normalize_header(key): clean(value) for key, value in row.items()}

    for pattern in patterns:
        value = normalized.get(normalize_header(pattern), "")
        if value:
            return value

    for pattern in patterns:
        needle = normalize_header(pattern)
        for key, value in normalized.items():
            if needle and needle in key and value:
                return value

    return ""


def find_exact_value(row: dict[str, Any], *headers: str) -> str:
    normalized = {normalize_header(key): clean(value) for key, value in row.items()}
    for header in headers:
        value = normalized.get(normalize_header(header), "")
        if value:
            return value
    return ""


def classify_status(sheet_name: str, status: str, next_step: str, comment: str) -> str:
    if normalize_header(sheet_name) == "leads":
        return "Inbox"

    text = normalize_header(" ".join([status, next_step, comment]))
    if any(needle in text for needle in ["skriv cv", "skriva cv", "anpassa cv", "uppdatera cv", "upphandling", "kompmatris"]):
        return "Skriv CV"
    if any(needle in text for needle in ["inte aktuell", "ej aktuell", "avbojt", "nej", "passar inte", "dublett", "stopp"]):
        return "Inte aktuell"
    if any(needle in text for needle in ["svarat", "skickat", "skapat i whoz", "delat whoz", "klar", "gatt vidare", "avvaktar", "intresse"]):
        return "Svarat"
    return "Inbox"


def normalize_assignment(row: dict[str, Any], source_row: int, import_id: int, sheet_name: str) -> dict[str, Any]:
    customer = find_exact_value(row, "Kund/organisation", "kund organisation") or find_value(
        row, "kund", "organisation"
    )
    role = find_exact_value(row, "Uppdrag/roll", "uppdrag roll") or find_value(
        row, "uppdrag", "roll", "titel"
    )
    status_text = find_value(row, "Status", "lage", "beslut")
    next_step = find_value(row, "Nästa steg", "nasta steg", "cv", "todo", "att göra")
    comment = find_value(row, "Kommentar", "anledning", "orsak", "notering", "anteckning")
    source_url = find_value(row, "Annons (url)", "annons", "url", "länk", "link")
    assignment_date = find_value(row, "Datum", "date", "skapad")
    tipped_by = find_value(row, "Tipsad av", "tipsad", "källa", "säljare", "rekryterare")
    status = classify_status(sheet_name, status_text, next_step, comment)

    raw = {str(key): clean(value) for key, value in row.items()}
    timestamp = now_iso()
    return {
        "import_id": import_id,
        "source_row": source_row,
        "customer": customer or "Okänd kund",
        "role": role or f"Uppdrag {source_row}",
        "status": status,
        "next_step": next_step,
        "comment": comment,
        "source_url": source_url,
        "assignment_date": assignment_date,
        "tipped_by": tipped_by,
        "raw_json": json.dumps(raw, ensure_ascii=False),
        "created_at": timestamp,
        "updated_at": timestamp,
        "raw": raw,
    }


def assignment_to_api(row: sqlite3.Row, fields: list[sqlite3.Row] | None = None) -> dict[str, Any]:
    return {
        "id": row["id"],
        "category": status_to_category(row["status"]),
        "customer": row["customer"] or "Okänd kund",
        "role": row["role"] or f"Uppdrag {row['id']}",
        "status": row["status"],
        "nextStep": row["next_step"] or "",
        "comment": row["comment"] or "",
        "source": row["source_url"] or "",
        "folderPath": row["folder_path"] or "",
        "date": row["assignment_date"] or "",
        "tippedBy": row["tipped_by"] or "",
        "raw": json.loads(row["raw_json"] or "{}"),
        "fields": [
            {"name": field["field_name"], "value": field["field_value"] or ""}
            for field in fields or []
        ],
    }


def status_to_category(status: str) -> str:
    normalized = normalize_header(status)
    if normalized == "skriv cv":
        return "cv"
    if normalized == "svarat":
        return "answered"
    if normalized == "inte aktuell":
        return "inactive"
    return "inbox"
