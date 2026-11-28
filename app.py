from __future__ import annotations

import io
import os
from flask import Flask, Response, jsonify, render_template, request, send_file

from telegram_core import handle_telegram_update, run_scheduled_telegram_report
from weather_core import (
    build_csv_bytes,
    build_excel_bytes,
    compute_summary,
    detect_current_slot,
    geocode_city,
    get_storage_mode,
    load_config,
    load_measurements,
    record_auto_measurement,
    save_config,
    sync_due_slots,
    update_manual_measurement,
)

app = Flask(__name__)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/data", methods=["GET"])
def api_data():
    cfg = load_config()
    rows = load_measurements()
    cur_date, cur_slot = detect_current_slot(cfg.get("timezone", "Asia/Jakarta"))
    return jsonify(
        {
            "config": cfg,
            "measurements": rows,
            "summary": compute_summary(rows),
            "current_slot": {"date": cur_date, "slot": cur_slot},
            "storage_mode": get_storage_mode(),
        }
    )


@app.route("/api/config", methods=["POST"])
def api_config():
    payload = request.get_json(force=True)
    cfg = save_config(payload)
    return jsonify({"status": "ok", "config": cfg})


@app.route("/api/geocode", methods=["GET"])
def api_geocode():
    q = request.args.get("q", "").strip()
    if len(q) < 2:
        return jsonify({"results": []})
    try:
        return jsonify({"results": geocode_city(q)})
    except Exception as exc:
        return jsonify({"error": str(exc), "results": []}), 502


@app.route("/api/fetch-now", methods=["POST"])
def api_fetch_now():
    payload = request.get_json(silent=True) or {}
    try:
        res = record_auto_measurement(
            target_date=payload.get("date"),
            target_slot=payload.get("slot"),
            force=bool(payload.get("force", True)),
        )
        return jsonify(res)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/sync", methods=["POST"])
def api_sync():
    payload = request.get_json(silent=True) or {}
    try:
        res = sync_due_slots(force=bool(payload.get("force", False)))
        return jsonify(res)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 500


@app.route("/api/cron", methods=["GET", "POST"])
def api_cron():
    expected = os.environ.get("CRON_SECRET", "").strip()
    if expected:
        auth_header = request.headers.get("Authorization", "")
        query_secret = request.args.get("secret", "")
        if auth_header != f"Bearer {expected}" and query_secret != expected:
            return jsonify({"error": "Unauthorized"}), 401

    slot = request.args.get("slot")
    target_slot = slot if slot in ("07:00", "12:00", "15:00") else None
    try:
        res = run_scheduled_telegram_report(target_slot=target_slot, send_excel=True)
        return jsonify(res)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 500


@app.route("/api/telegram", methods=["POST"])
def api_telegram():
    update = request.get_json(silent=True) or {}
    try:
        res = handle_telegram_update(update)
        return jsonify(res)
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/measurement", methods=["PUT"])
def api_measurement():
    payload = request.get_json(force=True)
    try:
        row = update_manual_measurement(payload)
        return jsonify({"status": "ok", "row": row})
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/export/csv", methods=["GET"])
def api_export_csv():
    data = build_csv_bytes()
    return Response(
        data,
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": 'attachment; filename="data_pengukuran_cuaca.csv"'},
    )


@app.route("/api/export/excel", methods=["GET"])
def api_export_excel():
    data = build_excel_bytes()
    return send_file(
        io.BytesIO(data),
        as_attachment=True,
        download_name="laporan_pengukuran_cuaca.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5050, debug=False)
