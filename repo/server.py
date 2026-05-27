from __future__ import annotations

from pathlib import Path
import subprocess
from tempfile import NamedTemporaryFile

from flask import Flask, jsonify, request, send_from_directory

from database import assignment_to_api, connect, init_db, now_iso, status_to_category
from import_excel import import_file

ROOT = Path(__file__).parent
app = Flask(__name__, static_folder=str(ROOT), static_url_path="")


@app.get("/")
def index():
    return send_from_directory(ROOT, "index.html")


@app.get("/api/assignments")
def list_assignments():
    init_db()
    with connect() as db:
        rows = db.execute("SELECT * FROM assignments ORDER BY id DESC").fetchall()
        payload = []
        for row in rows:
            fields = db.execute(
                "SELECT field_name, field_value FROM assignment_fields WHERE assignment_id = ? ORDER BY id",
                (row["id"],),
            ).fetchall()
            payload.append(assignment_to_api(row, fields))
    return jsonify({"assignments": payload})


@app.post("/api/import")
def import_assignments():
    upload = request.files.get("file")
    if not upload:
        return jsonify({"error": "Ingen fil skickades."}), 400

    suffix = Path(upload.filename or "upload.xlsx").suffix or ".xlsx"
    with NamedTemporaryFile(delete=False, suffix=suffix) as temp:
        upload.save(temp.name)
        temp_path = Path(temp.name)

    try:
        result = import_file(temp_path, preferred_sheet=request.form.get("sheet", ""), replace=True)
    finally:
        temp_path.unlink(missing_ok=True)

    return jsonify(result)


@app.patch("/api/assignments/<int:assignment_id>")
def update_assignment(assignment_id: int):
    payload = request.get_json(force=True, silent=True) or {}
    new_status = payload.get("status")
    if new_status not in {"Inbox", "Skriv CV", "Svarat", "Inte aktuell"}:
        return jsonify({"error": "Ogiltig status."}), 400

    with connect() as db:
        current = db.execute("SELECT * FROM assignments WHERE id = ?", (assignment_id,)).fetchone()
        if not current:
            return jsonify({"error": "Uppdraget finns inte."}), 404

        db.execute(
            "UPDATE assignments SET status = ?, updated_at = ? WHERE id = ?",
            (new_status, now_iso(), assignment_id),
        )
        db.execute(
            "INSERT INTO status_history (assignment_id, old_status, new_status, changed_at, note) VALUES (?, ?, ?, ?, ?)",
            (assignment_id, current["status"], new_status, now_iso(), payload.get("note", "")),
        )

    return jsonify({"id": assignment_id, "status": new_status, "category": status_to_category(new_status)})


@app.post("/api/assignments/<int:assignment_id>/open-folder")
def open_assignment_folder(assignment_id: int):
    with connect() as db:
        assignment = db.execute(
            "SELECT folder_path FROM assignments WHERE id = ?",
            (assignment_id,),
        ).fetchone()

    if not assignment:
        return jsonify({"error": "Uppdraget finns inte."}), 404

    folder_path = assignment["folder_path"]
    if not folder_path:
        return jsonify({"error": "Ingen mapp är kopplad till uppdraget."}), 400

    folder = Path(folder_path)
    if not folder.exists() or not folder.is_dir():
        return jsonify({"error": "Den kopplade mappen finns inte längre."}), 404

    subprocess.Popen(["explorer.exe", str(folder)])
    return jsonify({"opened": str(folder)})


if __name__ == "__main__":
    init_db()
    app.run(host="127.0.0.1", port=8765, debug=True)
