from __future__ import annotations

import csv
import io
import json
import os
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

import requests
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
IS_VERCEL = bool(os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV"))
DATA_DIR = Path("/tmp/weather-tracker-data") if IS_VERCEL else (BASE_DIR / "data")
EXPORTS_DIR = Path("/tmp/weather-tracker-exports") if IS_VERCEL else (BASE_DIR / "exports")
CONFIG_PATH = DATA_DIR / "config.json"
MEASUREMENTS_PATH = DATA_DIR / "measurements.json"

REDIS_KEY_CONFIG = "weather_tracker:config"
REDIS_KEY_MEASUREMENTS = "weather_tracker:measurements"

SLOTS = ["07:00", "12:00", "15:00"]

DEFAULT_CONFIG: dict[str, Any] = {
    "student_name": "",
    "student_nim": "",
    "app_source": "Info BMKG / Open-Meteo",
    "location_name": "Jakarta, Indonesia",
    "latitude": -6.2088,
    "longitude": 106.8456,
    "timezone": "Asia/Jakarta",
    "start_date": "2026-11-28",
    "days": 14,
}

WMO_CODE_ID: dict[int, str] = {
    0: "Cerah",
    1: "Cerah Berawan",
    2: "Berawan Sebagian",
    3: "Berawan / Mendung",
    45: "Berkabut",
    48: "Kabut Embun",
    51: "Gerimis Ringan",
    53: "Gerimis Sedang",
    55: "Gerimis Lebat",
    56: "Gerimis Beku Ringan",
    57: "Gerimis Beku Lebat",
    61: "Hujan Ringan",
    63: "Hujan Sedang",
    65: "Hujan Lebat",
    66: "Hujan Beku Ringan",
    67: "Hujan Beku Lebat",
    71: "Salju Ringan",
    73: "Salju Sedang",
    75: "Salju Lebat",
    77: "Butiran Salju",
    80: "Hujan Lokal Ringan",
    81: "Hujan Lokal Sedang",
    82: "Hujan Lokal Deras",
    85: "Hujan Salju Ringan",
    86: "Hujan Salju Lebat",
    95: "Hujan Petir",
    96: "Hujan Petir + Es Ringan",
    99: "Hujan Petir + Es Lebat",
}

COMPASS_ID = [
    "Utara (U)",
    "Timur Laut (TL)",
    "Timur (T)",
    "Tenggara (TG)",
    "Selatan (S)",
    "Barat Daya (BD)",
    "Barat (B)",
    "Barat Laut (BL)",
]


def _redis_creds() -> tuple[str | None, str | None]:
    url = os.environ.get("UPSTASH_REDIS_REST_URL") or os.environ.get("KV_REST_API_URL")
    token = os.environ.get("UPSTASH_REDIS_REST_TOKEN") or os.environ.get("KV_REST_API_TOKEN")
    if url and token:
        return url.rstrip("/"), token
    return None, None


def get_storage_mode() -> str:
    url, token = _redis_creds()
    if url and token:
        return "upstash_redis"
    if IS_VERCEL:
        return "vercel_tmp"
    return "local_file"


def _redis_get_json(key: str) -> Any | None:
    url, token = _redis_creds()
    if not url or not token:
        return None
    resp = requests.get(
        f"{url}/get/{key}",
        headers={"Authorization": f"Bearer {token}"},
        timeout=10,
    )
    resp.raise_for_status()
    raw = resp.json().get("result")
    if not raw:
        return None
    return json.loads(raw)


def _redis_set_json(key: str, value: Any) -> None:
    url, token = _redis_creds()
    if not url or not token:
        return
    resp = requests.post(
        url,
        headers={"Authorization": f"Bearer {token}"},
        json=["SET", key, json.dumps(value, ensure_ascii=False)],
        timeout=10,
    )
    resp.raise_for_status()


def ensure_dirs() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    EXPORTS_DIR.mkdir(parents=True, exist_ok=True)


def degrees_to_compass(deg: float | None) -> str:
    if deg is None:
        return ""
    idx = int(((deg + 22.5) % 360) // 45)
    return COMPASS_ID[idx]


def _now_in_tz(tz_name: str = "Asia/Jakarta") -> datetime:
    try:
        return datetime.now(ZoneInfo(tz_name))
    except Exception:
        return datetime.now()


def load_config() -> dict[str, Any]:
    if get_storage_mode() == "upstash_redis":
        data = _redis_get_json(REDIS_KEY_CONFIG)
        if isinstance(data, dict):
            merged = dict(DEFAULT_CONFIG)
            merged.update(data)
            return merged
        save_config(DEFAULT_CONFIG)
        return dict(DEFAULT_CONFIG)

    ensure_dirs()
    if not CONFIG_PATH.exists():
        save_config(DEFAULT_CONFIG)
        return dict(DEFAULT_CONFIG)
    with CONFIG_PATH.open("r", encoding="utf-8") as f:
        data = json.load(f)
    merged = dict(DEFAULT_CONFIG)
    merged.update(data)
    return merged


def save_config(cfg: dict[str, Any]) -> dict[str, Any]:
    merged = dict(DEFAULT_CONFIG)
    merged.update(cfg)
    if get_storage_mode() == "upstash_redis":
        _redis_set_json(REDIS_KEY_CONFIG, merged)
        return merged

    ensure_dirs()
    with CONFIG_PATH.open("w", encoding="utf-8") as f:
        json.dump(merged, f, indent=2, ensure_ascii=False)
    return merged


def _build_empty_schedule(start_date_str: str, days: int = 14) -> list[dict[str, Any]]:
    start = date.fromisoformat(start_date_str)
    rows: list[dict[str, Any]] = []
    for offset in range(days):
        d = start + timedelta(days=offset)
        d_str = d.isoformat()
        for slot in SLOTS:
            rows.append(
                {
                    "id": f"{d_str}_{slot}",
                    "day_num": offset + 1,
                    "date": d_str,
                    "slot": slot,
                    "temp_c": None,
                    "pressure_hpa": None,
                    "humidity_pct": None,
                    "wind_kmh": None,
                    "wind_dir": "",
                    "cloud_cover_pct": None,
                    "condition": "",
                    "source": "kosong",
                    "recorded_at": "",
                    "notes": "",
                }
            )
    return rows


def load_measurements() -> list[dict[str, Any]]:
    cfg = load_config()
    template = _build_empty_schedule(cfg["start_date"], int(cfg.get("days", 14)))

    existing: list[dict[str, Any]] | None = None
    if get_storage_mode() == "upstash_redis":
        data = _redis_get_json(REDIS_KEY_MEASUREMENTS)
        if isinstance(data, list):
            existing = data
        else:
            save_measurements(template)
            return template
    else:
        ensure_dirs()
        if not MEASUREMENTS_PATH.exists():
            save_measurements(template)
            return template
        with MEASUREMENTS_PATH.open("r", encoding="utf-8") as f:
            existing = json.load(f)

    by_id = {row["id"]: row for row in existing}
    merged: list[dict[str, Any]] = []
    for item in template:
        if item["id"] in by_id:
            row = dict(item)
            row.update(by_id[item["id"]])
            row["day_num"] = item["day_num"]
            merged.append(row)
        else:
            merged.append(item)
    return merged


def save_measurements(rows: list[dict[str, Any]]) -> None:
    if get_storage_mode() == "upstash_redis":
        _redis_set_json(REDIS_KEY_MEASUREMENTS, rows)
        return

    ensure_dirs()
    with MEASUREMENTS_PATH.open("w", encoding="utf-8") as f:
        json.dump(rows, f, indent=2, ensure_ascii=False)


def geocode_city(query: str) -> list[dict[str, Any]]:
    resp = requests.get(
        "https://geocoding-api.open-meteo.com/v1/search",
        params={"name": query, "count": 8, "language": "id", "format": "json"},
        timeout=15,
    )
    resp.raise_for_status()
    payload = resp.json()
    results = []
    for item in payload.get("results", []):
        parts = [item.get("name", ""), item.get("admin1", ""), item.get("country", "")]
        label = ", ".join(p for p in parts if p)
        results.append(
            {
                "name": label,
                "latitude": item["latitude"],
                "longitude": item["longitude"],
                "timezone": item.get("timezone", "Asia/Jakarta"),
            }
        )
    return results


def fetch_live_weather(lat: float, lon: float, timezone: str = "Asia/Jakarta") -> dict[str, Any]:
    resp = requests.get(
        "https://api.open-meteo.com/v1/forecast",
        params={
            "latitude": lat,
            "longitude": lon,
            "current": ",".join(
                [
                    "temperature_2m",
                    "relative_humidity_2m",
                    "pressure_msl",
                    "wind_speed_10m",
                    "wind_direction_10m",
                    "cloud_cover",
                    "weather_code",
                ]
            ),
            "wind_speed_unit": "kmh",
            "timezone": timezone,
        },
        timeout=15,
    )
    resp.raise_for_status()
    data = resp.json()
    cur = data["current"]
    wmo = int(cur.get("weather_code", 0))
    return {
        "temp_c": round(float(cur["temperature_2m"]), 1),
        "pressure_hpa": round(float(cur["pressure_msl"]), 1),
        "humidity_pct": round(float(cur["relative_humidity_2m"]), 1),
        "wind_kmh": round(float(cur["wind_speed_10m"]), 1),
        "wind_dir": degrees_to_compass(cur.get("wind_direction_10m")),
        "cloud_cover_pct": round(float(cur.get("cloud_cover", 0)), 0),
        "condition": WMO_CODE_ID.get(wmo, f"Kode Cuaca {wmo}"),
        "recorded_at": _now_in_tz(timezone).strftime("%Y-%m-%d %H:%M:%S"),
    }


def fetch_hourly_history(lat: float, lon: float, timezone: str = "Asia/Jakarta") -> dict[str, dict[str, Any]]:
    resp = requests.get(
        "https://api.open-meteo.com/v1/forecast",
        params={
            "latitude": lat,
            "longitude": lon,
            "hourly": ",".join(
                [
                    "temperature_2m",
                    "relative_humidity_2m",
                    "pressure_msl",
                    "wind_speed_10m",
                    "wind_direction_10m",
                    "cloud_cover",
                    "weather_code",
                ]
            ),
            "wind_speed_unit": "kmh",
            "past_days": 14,
            "forecast_days": 1,
            "timezone": timezone,
        },
        timeout=20,
    )
    resp.raise_for_status()
    hourly = resp.json().get("hourly", {})
    times = hourly.get("time", [])
    by_slot: dict[str, dict[str, Any]] = {}
    for i, t_str in enumerate(times):
        # Format: YYYY-MM-DDTHH:MM
        if "T" not in t_str:
            continue
        d_part, hm_part = t_str.split("T", 1)
        if hm_part not in SLOTS:
            continue
        temp = hourly["temperature_2m"][i]
        pres = hourly["pressure_msl"][i]
        hum = hourly["relative_humidity_2m"][i]
        wind = hourly["wind_speed_10m"][i]
        wdir = hourly["wind_direction_10m"][i]
        cloud = hourly["cloud_cover"][i]
        wmo = hourly["weather_code"][i]
        if temp is None:
            continue
        by_slot[f"{d_part}_{hm_part}"] = {
            "temp_c": round(float(temp), 1),
            "pressure_hpa": round(float(pres), 1) if pres is not None else None,
            "humidity_pct": round(float(hum), 1) if hum is not None else None,
            "wind_kmh": round(float(wind), 1) if wind is not None else None,
            "wind_dir": degrees_to_compass(wdir),
            "cloud_cover_pct": round(float(cloud), 0) if cloud is not None else None,
            "condition": WMO_CODE_ID.get(int(wmo), f"Kode Cuaca {wmo}") if wmo is not None else "",
        }
    return by_slot


def detect_current_slot(tz_name: str = "Asia/Jakarta") -> tuple[str, str]:
    now = _now_in_tz(tz_name)
    hour = now.hour + now.minute / 60.0
    if hour < 9.5:
        slot = "07:00"
    elif hour < 13.5:
        slot = "12:00"
    else:
        slot = "15:00"
    return now.date().isoformat(), slot


def record_auto_measurement(
    target_date: str | None = None,
    target_slot: str | None = None,
    force: bool = True,
) -> dict[str, Any]:
    cfg = load_config()
    rows = load_measurements()
    cur_date, cur_slot = detect_current_slot(cfg.get("timezone", "Asia/Jakarta"))
    d_str = target_date or cur_date
    slot = target_slot or cur_slot
    row_id = f"{d_str}_{slot}"

    target_row = next((r for r in rows if r["id"] == row_id), None)
    if target_row is None:
        raise ValueError(
            f"Slot {d_str} {slot} berada di luar periode pengukuran ({cfg['start_date']}, {cfg['days']} hari)."
        )

    if not force and target_row.get("source") == "manual":
        return {"status": "skipped_manual", "row": target_row}

    weather = fetch_live_weather(cfg["latitude"], cfg["longitude"], cfg["timezone"])
    target_row.update(weather)
    target_row["source"] = "otomatis"
    if not target_row.get("notes"):
        target_row["notes"] = f"Auto Open-Meteo ({cfg['location_name']})"
    save_measurements(rows)
    if get_storage_mode() == "local_file":
        export_csv(rows)
    return {"status": "updated", "row": target_row}


def sync_due_slots(force: bool = False) -> dict[str, Any]:
    """Auto-fill all scheduled slots up to current local time using Open-Meteo hourly data."""
    cfg = load_config()
    tz_name = cfg.get("timezone", "Asia/Jakarta")
    now = _now_in_tz(tz_name)
    rows = load_measurements()
    hourly_map = fetch_hourly_history(cfg["latitude"], cfg["longitude"], tz_name)

    updated_ids: list[str] = []
    skipped_manual: list[str] = []
    now_naive = now.replace(tzinfo=None)

    for row in rows:
        slot_dt = datetime.strptime(f"{row['date']} {row['slot']}", "%Y-%m-%d %H:%M")
        if slot_dt > now_naive:
            continue
        if row.get("source") == "manual" and not force:
            skipped_manual.append(row["id"])
            continue
        if row.get("source") == "otomatis" and not force:
            continue
        reading = hourly_map.get(row["id"])
        if not reading:
            continue
        row.update(reading)
        row["source"] = "otomatis"
        row["recorded_at"] = now.strftime("%Y-%m-%d %H:%M:%S")
        if not row.get("notes"):
            row["notes"] = f"Auto-Sync Open-Meteo ({cfg['location_name']})"
        updated_ids.append(row["id"])

    if updated_ids:
        save_measurements(rows)
        if get_storage_mode() == "local_file":
            export_csv(rows)

    return {
        "status": "ok",
        "updated_count": len(updated_ids),
        "updated_ids": updated_ids,
        "skipped_manual_count": len(skipped_manual),
        "checked_at": now.strftime("%Y-%m-%d %H:%M:%S"),
    }


def update_manual_measurement(payload: dict[str, Any]) -> dict[str, Any]:
    cfg = load_config()
    rows = load_measurements()
    row_id = payload.get("id") or f"{payload['date']}_{payload['slot']}"
    target_row = next((r for r in rows if r["id"] == row_id), None)
    if target_row is None:
        raise ValueError(f"Slot {row_id} tidak ditemukan.")

    if payload.get("clear"):
        target_row.update(
            {
                "temp_c": None,
                "pressure_hpa": None,
                "humidity_pct": None,
                "wind_kmh": None,
                "wind_dir": "",
                "cloud_cover_pct": None,
                "condition": "",
                "source": "kosong",
                "recorded_at": "",
                "notes": "",
            }
        )
    else:
        def _num(val: Any) -> float | None:
            if val is None or val == "":
                return None
            return round(float(val), 2)

        target_row["temp_c"] = _num(payload.get("temp_c"))
        target_row["pressure_hpa"] = _num(payload.get("pressure_hpa"))
        target_row["humidity_pct"] = _num(payload.get("humidity_pct"))
        target_row["wind_kmh"] = _num(payload.get("wind_kmh"))
        target_row["cloud_cover_pct"] = _num(payload.get("cloud_cover_pct"))
        target_row["wind_dir"] = str(payload.get("wind_dir", "")).strip()
        target_row["condition"] = str(payload.get("condition", "")).strip()
        target_row["notes"] = str(payload.get("notes", "")).strip()
        target_row["source"] = "manual"
        target_row["recorded_at"] = _now_in_tz(cfg.get("timezone", "Asia/Jakarta")).strftime(
            "%Y-%m-%d %H:%M:%S"
        )

    save_measurements(rows)
    if get_storage_mode() == "local_file":
        export_csv(rows)
    return target_row


def compute_summary(rows: list[dict[str, Any]]) -> dict[str, Any]:
    filled = [r for r in rows if r.get("source") != "kosong" and r.get("temp_c") is not None]

    def _stats(key: str) -> dict[str, float | None]:
        vals = [float(r[key]) for r in filled if r.get(key) is not None]
        if not vals:
            return {"avg": None, "min": None, "max": None}
        return {
            "avg": round(sum(vals) / len(vals), 2),
            "min": round(min(vals), 2),
            "max": round(max(vals), 2),
        }

    return {
        "total_slots": len(rows),
        "filled_slots": len(filled),
        "completion_pct": round((len(filled) / len(rows)) * 100, 1) if rows else 0.0,
        "temp_c": _stats("temp_c"),
        "pressure_hpa": _stats("pressure_hpa"),
        "humidity_pct": _stats("humidity_pct"),
        "wind_kmh": _stats("wind_kmh"),
    }


def build_csv_bytes(rows: list[dict[str, Any]] | None = None) -> bytes:
    rows = rows if rows is not None else load_measurements()
    buf = io.StringIO()
    headers = [
        "Hari Ke",
        "Tanggal",
        "Waktu",
        "Suhu Udara (°C)",
        "Tekanan Udara (hPa)",
        "Kelembaban Udara (%)",
        "Kecepatan Angin (km/jam)",
        "Arah Angin",
        "Tutupan Awan (%)",
        "Kondisi Cuaca",
        "Sumber Data",
        "Waktu Catat",
        "Catatan",
    ]
    writer = csv.writer(buf)
    writer.writerow(headers)
    for r in rows:
        writer.writerow(
            [
                r["day_num"],
                r["date"],
                r["slot"],
                "" if r["temp_c"] is None else r["temp_c"],
                "" if r["pressure_hpa"] is None else r["pressure_hpa"],
                "" if r["humidity_pct"] is None else r["humidity_pct"],
                "" if r["wind_kmh"] is None else r["wind_kmh"],
                r.get("wind_dir", ""),
                "" if r.get("cloud_cover_pct") is None else r["cloud_cover_pct"],
                r.get("condition", ""),
                r.get("source", "kosong"),
                r.get("recorded_at", ""),
                r.get("notes", ""),
            ]
        )
    return buf.getvalue().encode("utf-8-sig")


def export_csv(rows: list[dict[str, Any]] | None = None) -> Path:
    ensure_dirs()
    out_path = EXPORTS_DIR / "data_pengukuran_cuaca.csv"
    out_path.write_bytes(build_csv_bytes(rows))
    return out_path


def build_excel_bytes() -> bytes:
    cfg = load_config()
    rows = load_measurements()

    wb = Workbook()
    ws = wb.active
    ws.title = "Data Pengukuran"

    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=14, bold=True, color="1E3A5F")
    sub_font = Font(name="Calibri", size=10, italic=True, color="475569")
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "DATA PENGUKURAN CUACA HARIAN (14 HARI)"
    ws["A1"].font = title_font
    ws["A2"] = (
        f"Lokasi: {cfg['location_name']} | Mahasiswa: {cfg['student_name'] or '-'} "
        f"({cfg['student_nim'] or '-'}) | Alat: {cfg['app_source']}"
    )
    ws["A2"].font = sub_font

    headers = [
        "Hari Ke",
        "Tanggal",
        "Waktu",
        "Suhu (°C)",
        "Tekanan (hPa)",
        "Kelembaban (%)",
        "Kecepatan Angin (km/jam)",
        "Arah Angin",
        "Tutupan Awan (%)",
        "Kondisi Cuaca",
        "Sumber",
        "Catatan",
    ]
    start_row = 4
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for idx, r in enumerate(rows, start=start_row + 1):
        vals = [
            r["day_num"],
            r["date"],
            r["slot"],
            r["temp_c"],
            r["pressure_hpa"],
            r["humidity_pct"],
            r["wind_kmh"],
            r.get("wind_dir", ""),
            r.get("cloud_cover_pct"),
            r.get("condition", ""),
            r.get("source", "kosong"),
            r.get("notes", ""),
        ]
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=idx, column=col_idx, value=val)
            cell.border = border
            if col_idx in (1, 2, 3, 11):
                cell.alignment = Alignment(horizontal="center")

    last_data_row = start_row + len(rows)
    summary_start = last_data_row + 2
    labels = [("Rata-rata", "AVERAGE"), ("Minimum", "MIN"), ("Maksimum", "MAX")]
    for offset, (label, fn) in enumerate(labels):
        r_idx = summary_start + offset
        ws.cell(row=r_idx, column=3, value=label).font = Font(bold=True)
        for col_idx in (4, 5, 6, 7):
            col_let = get_column_letter(col_idx)
            c = ws.cell(
                row=r_idx,
                column=col_idx,
                value=f'=IFERROR({fn}({col_let}{start_row + 1}:{col_let}{last_data_row}), "")',
            )
            c.font = Font(bold=True)
            c.number_format = "0.00"

    widths = [9, 13, 9, 12, 15, 16, 22, 16, 16, 20, 11, 28]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws2 = wb.create_sheet("Ringkasan & Grafik")
    s2_headers = [
        "Tanggal",
        "Suhu Rata-rata (°C)",
        "Tekanan Rata-rata (hPa)",
        "Kelembaban Rata-rata (%)",
        "Angin Rata-rata (km/jam)",
    ]
    for col_idx, h in enumerate(s2_headers, start=1):
        c = ws2.cell(row=1, column=col_idx, value=h)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    dates = sorted({r["date"] for r in rows})
    for idx, d_str in enumerate(dates, start=2):
        day_rows = [r for r in rows if r["date"] == d_str]
        ws2.cell(row=idx, column=1, value=d_str).border = border
        for col_idx, key in enumerate(["temp_c", "pressure_hpa", "humidity_pct", "wind_kmh"], start=2):
            vals = [float(r[key]) for r in day_rows if r.get(key) is not None]
            avg_val = round(sum(vals) / len(vals), 2) if vals else None
            c = ws2.cell(row=idx, column=col_idx, value=avg_val)
            c.border = border
            c.number_format = "0.00"

    for i, w in enumerate([14, 20, 23, 24, 24], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    chart_specs = [
        ("Kurva Suhu Udara Harian (°C)", 2, "G2"),
        ("Kurva Tekanan Udara Harian (hPa)", 3, "G18"),
        ("Kurva Kelembaban Udara Harian (%)", 4, "P2"),
        ("Kurva Kecepatan Angin Harian (km/jam)", 5, "P18"),
    ]
    cats = Reference(ws2, min_col=1, min_row=2, max_row=1 + len(dates))
    for title, col_idx, anchor in chart_specs:
        chart = LineChart()
        chart.title = title
        chart.style = 10
        chart.y_axis.title = s2_headers[col_idx - 1]
        chart.x_axis.title = "Tanggal"
        data_ref = Reference(ws2, min_col=col_idx, min_row=1, max_row=1 + len(dates))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats)
        chart.legend = None
        chart.width = 16
        chart.height = 8
        ws2.add_chart(chart, anchor)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_excel() -> Path:
    ensure_dirs()
    out_path = EXPORTS_DIR / "laporan_pengukuran_cuaca.xlsx"
    out_path.write_bytes(build_excel_bytes())
    return out_path
