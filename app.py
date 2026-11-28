from __future__ import annotations

import os
import re
import uuid
from datetime import datetime
from pathlib import Path
from threading import RLock

from flask import Flask, jsonify, render_template, request
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
EXCEL_FILE = Path(os.environ.get("AUSC_EXCEL_FILE", DATA_DIR / "society_applications.xlsx"))
EXCEL_FILE.parent.mkdir(parents=True, exist_ok=True)

SOCIETIES = [
    "Debate & Literary Society",
    "Engineering Society",
    "Computer Society",
    "Sports Society",
    "Community Welfare Society",
    "Career Counselling & Entrepreneurial",
    "Art, Music ,Design, Theatre and Dramas Society",
    "AU GO Green & Aror Beautification Society",
    "Tourism and Heritage",
    "Aror Exhibition Society",
]
POSITIONS = {"Coordinator", "Treasurer"}
HEADERS = [
    "Application ID", "SAP ID", "Full Name", "Program", "Batch", "Section",
    "Email", "Mobile Number", "CGPA", "Society 1", "Position 1",
    "Society 2", "Position 2", "Previous Experience", "Reason for Joining",
    "Submitted At",
]
_excel_lock = RLock()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 1 * 1024 * 1024


def ensure_workbook() -> None:
    if EXCEL_FILE.exists():
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Applications"
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="6D0411")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}1"
    ws.row_dimensions[1].height = 30
    widths = [20, 18, 26, 28, 12, 12, 30, 18, 10, 22, 18, 22, 18, 38, 48, 22]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    wb.save(EXCEL_FILE)


def clean(value: object, limit: int = 1000) -> str:
    return str(value or "").strip()[:limit]


def validate(data: object) -> tuple[dict | None, str | None]:
    if not isinstance(data, dict):
        return None, "Invalid application data."
    fields = {
        "sap_id": 40, "full_name": 120, "program": 120, "batch": 30,
        "section": 30, "email": 160, "phone": 40, "society_1": 60,
        "position_1": 30, "society_2": 60, "position_2": 30,
        "experience": 2000, "reason": 3000,
    }
    item = {key: clean(data.get(key), limit) for key, limit in fields.items()}

    required = ["sap_id", "full_name", "program", "batch", "section", "email", "phone",
                "society_1", "position_1", "reason"]

    missing = [key for key in required if not item[key]]
    if missing:
        return None, "Please complete all required fields."
    if not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", item["email"]):
        return None, "Please enter a valid email address."
    try:
        cgpa = float(data.get("cgpa"))
    except (TypeError, ValueError):
        return None, "Please enter a valid CGPA."
    if not 2.2 <= cgpa <= 4.0:
        return None, "CGPA must be between 2.20 and 4.00."
    if item["society_1"] not in SOCIETIES:
        return None, "Please select a valid society."
    if item["position_1"] not in POSITIONS:
        return None, "Please select Coordinator or Treasurer for your society."
    if item["society_2"] or item["position_2"]:
        if item["society_2"] not in SOCIETIES:
            return None, "Please select a valid second society."
        if item["society_1"] == item["society_2"]:
            return None, "Please select two different societies."
        if item["position_2"] not in POSITIONS:
            return None, "Please select Coordinator or Treasurer for your second society."
    item["cgpa"] = cgpa
    return item, None
def existing_sap_id(sap_id: str) -> bool:
    ensure_workbook()
    wb = load_workbook(EXCEL_FILE, read_only=True, data_only=True)
    try:
        ws = wb["Applications"]
        for row in ws.iter_rows(min_row=2, min_col=2, max_col=2, values_only=True):
            if row[0] is not None and str(row[0]).strip().casefold() == sap_id.casefold():
                return True
        return False
    finally:
        wb.close()


def append_application(item: dict) -> str:
    ensure_workbook()
    application_id = "AUSC-" + uuid.uuid4().hex[:10].upper()
    submitted_at = datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")
    row = [application_id, item["sap_id"], item["full_name"], item["program"], item["batch"],
           item["section"], item["email"], item["phone"], item["cgpa"], item["society_1"],
           item["position_1"], item["society_2"], item["position_2"], item["experience"],
           item["reason"], submitted_at]
    with _excel_lock:
        wb = load_workbook(EXCEL_FILE)
        ws = wb["Applications"]
        ws.append(row)
        for cell in ws[ws.max_row]:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        wb.save(EXCEL_FILE)
        wb.close()
    return application_id


@app.get("/")
def home():
    return render_template("index.html")


@app.get("/health")
def health():
    return jsonify({"status": "ok", "service": "AUSC Society Applications"})


@app.post("/api/applications")
def submit_application():
    item, error = validate(request.get_json(silent=True))
    if error:
        return jsonify({"error": error}), 400
    try:
        with _excel_lock:
            if existing_sap_id(item["sap_id"]):
                return jsonify({"error": "An application with this SAP ID has already been submitted."}), 409
            application_id = append_application(item)
        return jsonify({"success": True, "application_id": application_id}), 201
    except PermissionError:
        return jsonify({"error": "The Excel workbook is currently open. Close it and submit again."}), 503
    except Exception:
        app.logger.exception("Unable to save application to Excel")
        return jsonify({"error": "The application could not be saved. Please try again later."}), 500


@app.errorhandler(413)
def too_large(_error):
    return jsonify({"error": "Application data is too large."}), 413


if __name__ == "__main__":
    ensure_workbook()
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")), debug=False)
