import os
import io
from datetime import datetime, timezone, timedelta

import requests
from flask import Flask, request, jsonify, render_template, send_file
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)

SUPABASE_URL = os.environ["SUPABASE_URL"]
SUPABASE_KEY = os.environ["SUPABASE_SERVICE_KEY"]
API_KEY      = os.environ["API_KEY"]

TABLE    = "monitoring"
WIB      = timezone(timedelta(hours=7))
HEADERS  = {
    "apikey": SUPABASE_KEY,
    "Content-Type": "application/json",
}
REST_URL = f"{SUPABASE_URL}/rest/v1/{TABLE}"


def parse_waktu(iso_str):
    dt = datetime.fromisoformat(iso_str.replace("Z", "+00:00"))
    return dt.astimezone(WIB)


def format_row(r):
    dt = parse_waktu(r["created_at"])
    return {
        "ts": dt.timestamp(),
        "waktu": dt.strftime("%d-%m-%Y %H:%M:%S"),
        "suhu_gardu": r["suhu_gardu"],
        "kelembapan": r["kelembapan"],
        "suhu_kubikel": r["suhu_kubikel"],
    }


@app.route("/")
def dashboard():
    return render_template("index.html")


@app.route("/api/data", methods=["POST"])
def terima_data():
    if request.headers.get("X-API-KEY") != API_KEY:
        return jsonify(error="unauthorized"), 401

    data = request.get_json(silent=True) or {}
    row = {
        "suhu_gardu":   data.get("suhu_gardu"),
        "kelembapan":   data.get("kelembapan"),
        "suhu_kubikel": data.get("suhu_kubikel"),
    }

    res = requests.post(REST_URL, headers=HEADERS, json=row, timeout=10)
    if res.status_code not in (200, 201):
        return jsonify(ok=False, detail=res.text), 500

    return jsonify(ok=True)


@app.route("/api/history")
def ambil_history():
    limit = request.args.get("limit", default=60, type=int)
    res = requests.get(
        REST_URL,
        headers=HEADERS,
        params={"select": "*", "order": "id.desc", "limit": limit},
        timeout=10,
    )
    rows = res.json() if res.ok else []
    rows.reverse()
    return jsonify([format_row(r) for r in rows])


@app.route("/api/download")
def download_excel():
    res = requests.get(
        REST_URL,
        headers=HEADERS,
        params={"select": "*", "order": "id.asc", "limit": 100000},
        timeout=30,
    )
    rows = res.json() if res.ok else []

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"

    headers = ["No", "Waktu", "Suhu Gardu (°C)", "Kelembapan Gardu (%)", "Suhu Kubikel (°C)"]
    ws.append(headers)

    fill = PatternFill("solid", fgColor="1F4E78")
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for i, r in enumerate(rows, start=1):
        dt = parse_waktu(r["created_at"])
        ws.append([i, dt.strftime("%d-%m-%Y %H:%M:%S"),
                   r["suhu_gardu"], r["kelembapan"], r["suhu_kubikel"]])

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 20
    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    nama = f"data_monitoring_{datetime.now(WIB).strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=nama,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))