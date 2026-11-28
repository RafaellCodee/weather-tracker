from __future__ import annotations

import io
import os
from pathlib import Path
from typing import Any

import requests

from weather_core import (
    BASE_DIR,
    build_excel_bytes,
    compute_summary,
    detect_current_slot,
    export_csv,
    export_excel,
    geocode_city,
    get_storage_mode,
    load_config,
    load_measurements,
    record_auto_measurement,
    save_config,
    sync_due_slots,
    update_manual_measurement,
)


def load_local_env() -> None:
    """Load key=value pairs from .env if present (without external deps)."""
    env_path = BASE_DIR / ".env"
    if not env_path.exists():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        if k and k not in os.environ:
            os.environ[k] = v


def get_telegram_config() -> tuple[str, str]:
    load_local_env()
    token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    return token, chat_id


def _tg_api(method: str, token: str, **kwargs: Any) -> dict[str, Any]:
    url = f"https://api.telegram.org/bot{token}/{method}"
    resp = requests.post(url, timeout=25, **kwargs)
    resp.raise_for_status()
    return resp.json()


def send_message(chat_id: str | int, text: str, token: str | None = None) -> dict[str, Any]:
    tok = token or get_telegram_config()[0]
    if not tok:
        raise ValueError("TELEGRAM_BOT_TOKEN belum diatur.")
    return _tg_api(
        "sendMessage",
        tok,
        json={
            "chat_id": str(chat_id),
            "text": text,
            "parse_mode": "HTML",
        },
    )


def send_excel_file(
    chat_id: str | int,
    caption: str = "📊 File Excel pengukuran cuaca terbaru (otomatis ter-update).",
    token: str | None = None,
) -> dict[str, Any]:
    tok = token or get_telegram_config()[0]
    if not tok:
        raise ValueError("TELEGRAM_BOT_TOKEN belum diatur.")
    excel_bytes = build_excel_bytes()
    if get_storage_mode() == "local_file":
        export_excel()
        export_csv()
    files = {
        "document": (
            "laporan_pengukuran_cuaca.xlsx",
            io.BytesIO(excel_bytes),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    }
    return _tg_api(
        "sendDocument",
        tok,
        data={"chat_id": str(chat_id), "caption": caption},
        files=files,
    )


def format_reading_message(row: dict[str, Any], cfg: dict[str, Any], summary: dict[str, Any]) -> str:
    wind_dir = f" ({row['wind_dir']})" if row.get("wind_dir") else ""
    cloud = f"{row['cloud_cover_pct']}%" if row.get("cloud_cover_pct") is not None else "-"
    return (
        f"🌦️ <b>Laporan Pengukuran Cuaca Otomatis</b>\n"
        f"📍 Lokasi: <b>{cfg['location_name']}</b>\n"
        f"📅 Hari ke-{row['day_num']} | {row['date']} pukul <b>{row['slot']} WIB</b>\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"🌡️ Suhu Udara: <b>{row['temp_c']} °C</b>\n"
        f"🧭 Tekanan Udara: <b>{row['pressure_hpa']} hPa</b>\n"
        f"💧 Kelembaban: <b>{row['humidity_pct']} %</b>\n"
        f"💨 Kecepatan Angin: <b>{row['wind_kmh']} km/jam</b>{wind_dir}\n"
        f"☁️ Tutupan Awan: <b>{cloud}</b>\n"
        f"🌤️ Kondisi Cuaca: <b>{row.get('condition') or '-'}</b>\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"📈 Progres: <b>{summary['filled_slots']}/{summary['total_slots']}</b> ({summary['completion_pct']}%)\n"
        f"📌 Sumber: {row.get('source', 'otomatis')}"
    )


def format_status_message(cfg: dict[str, Any], summary: dict[str, Any]) -> str:
    def _rng(stat: dict[str, Any], unit: str) -> str:
        if stat["avg"] is None:
            return "-"
        return f"Rata-rata {stat['avg']} {unit} (Min {stat['min']} / Maks {stat['max']})"

    return (
        f"📊 <b>Ringkasan Pengukuran Cuaca (14 Hari)</b>\n"
        f"📍 Lokasi: <b>{cfg['location_name']}</b>\n"
        f"✅ Progres: <b>{summary['filled_slots']}/{summary['total_slots']}</b> slot ({summary['completion_pct']}%)\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"🌡️ Suhu: {_rng(summary['temp_c'], '°C')}\n"
        f"🧭 Tekanan: {_rng(summary['pressure_hpa'], 'hPa')}\n"
        f"💧 Kelembaban: {_rng(summary['humidity_pct'], '%')}\n"
        f"💨 Angin: {_rng(summary['wind_kmh'], 'km/jam')}"
    )


def run_scheduled_telegram_report(
    target_date: str | None = None,
    target_slot: str | None = None,
    send_excel: bool = True,
) -> dict[str, Any]:
    """Fetch weather, update local Excel if local, and send report + Excel to Telegram."""
    cfg = load_config()
    tz_name = cfg.get("timezone", "Asia/Jakarta")
    d_str, slot = detect_current_slot(tz_name)
    d_str = target_date or d_str
    slot = target_slot or slot

    # Always sync due slots + capture current slot live
    live_res = None
    try:
        live_res = record_auto_measurement(target_date=d_str, target_slot=slot, force=False)
    except ValueError:
        live_res = None
    sync_res = sync_due_slots(force=False)

    rows = load_measurements()
    summary = compute_summary(rows)

    excel_local_path: str | None = None
    if get_storage_mode() == "local_file":
        excel_local_path = str(export_excel())
        export_csv(rows)

    token, chat_id = get_telegram_config()
    telegram_sent = False
    if token and chat_id:
        if live_res and live_res.get("row") and live_res["row"].get("temp_c") is not None:
            msg = format_reading_message(live_res["row"], cfg, summary)
        elif sync_res["updated_count"] > 0:
            last_id = sync_res["updated_ids"][-1]
            last_row = next((r for r in rows if r["id"] == last_id), None)
            msg = (
                format_reading_message(last_row, cfg, summary)
                if last_row
                else format_status_message(cfg, summary)
            )
            if sync_res["updated_count"] > 1:
                msg += f"\n\n🔄 Total {sync_res['updated_count']} slot otomatis terisi."
        else:
            msg = format_status_message(cfg, summary)

        send_message(chat_id, msg, token=token)
        if send_excel:
            send_excel_file(
                chat_id,
                caption=f"📊 Excel ter-update ({d_str} {slot} WIB) — Progres {summary['filled_slots']}/{summary['total_slots']}",
                token=token,
            )
        telegram_sent = True

    return {
        "status": "ok",
        "slot": f"{d_str}_{slot}",
        "live": live_res,
        "sync": sync_res,
        "excel_local_path": excel_local_path,
        "telegram_sent": telegram_sent,
    }


def handle_telegram_update(update: dict[str, Any]) -> dict[str, Any]:
    """Process an incoming Telegram message/command (works for webhook & polling)."""
    message = update.get("message") or update.get("edited_message")
    if not message or "text" not in message:
        return {"ok": True, "ignored": True}

    chat_id = message["chat"]["id"]
    text = message["text"].strip()
    token, allowed_chat = get_telegram_config()

    # Optional access control if TELEGRAM_CHAT_ID is configured
    if allowed_chat and str(chat_id) != str(allowed_chat):
        send_message(
            chat_id,
            f"⛔ Bot ini dikunci untuk pemiliknya.\nChat ID Anda: <code>{chat_id}</code>",
            token=token,
        )
        return {"ok": True, "unauthorized": True}

    cmd_parts = text.split()
    cmd = cmd_parts[0].lower().split("@")[0]

    if cmd in ("/start", "/help"):
        help_text = (
            "🤖 <b>Bot Tracker Pengukuran Cuaca (14 Hari)</b>\n"
            f"Chat ID Anda: <code>{chat_id}</code>\n\n"
            "<b>Daftar Perintah:</b>\n"
            "• /cuaca — Ambil data cuaca sekarang + kirim Excel terbaru\n"
            "• /sync — Isi otomatis semua slot (07:00, 12:00, 15:00) yang sudah lewat\n"
            "• /excel — Unduh file Excel (.xlsx) lengkap dengan grafik\n"
            "• /status — Lihat progres & statistik rata-rata\n"
            "• /lokasi &lt;kota&gt; — Ubah lokasi pengukuran (mis. <code>/lokasi Bandung</code>)\n"
            "• /manual &lt;tgl&gt; &lt;jam&gt; &lt;suhu&gt; &lt;tekanan&gt; &lt;lembab&gt; &lt;angin&gt; &lt;kondisi&gt;\n"
            "  Contoh: <code>/manual 2026-11-28 07:00 26.5 1011 82 6.2 Cerah Berawan</code>"
        )
        send_message(chat_id, help_text, token=token)
        return {"ok": True, "cmd": cmd}

    if cmd in ("/cuaca", "/ambil"):
        try:
            cfg = load_config()
            res = record_auto_measurement(force=True)
            rows = load_measurements()
            summary = compute_summary(rows)
            send_message(chat_id, format_reading_message(res["row"], cfg, summary), token=token)
            send_excel_file(
                chat_id,
                caption=f"📊 Excel ter-update otomatis ({res['row']['date']} {res['row']['slot']} WIB)",
                token=token,
            )
        except Exception as exc:
            send_message(chat_id, f"❌ Gagal mengambil cuaca: {exc}", token=token)
        return {"ok": True, "cmd": cmd}

    if cmd == "/sync":
        try:
            cfg = load_config()
            res = sync_due_slots(force=False)
            summary = compute_summary(load_measurements())
            send_message(
                chat_id,
                f"🔄 Sinkronisasi selesai!\n"
                f"• Slot baru terisi: <b>{res['updated_count']}</b>\n"
                f"• Progres: <b>{summary['filled_slots']}/{summary['total_slots']}</b> ({summary['completion_pct']}%)\n"
                f"📍 Lokasi: {cfg['location_name']}",
                token=token,
            )
            send_excel_file(chat_id, caption="📊 File Excel terbaru setelah sinkronisasi.", token=token)
        except Exception as exc:
            send_message(chat_id, f"❌ Gagal sinkronisasi: {exc}", token=token)
        return {"ok": True, "cmd": cmd}

    if cmd == "/excel":
        summary = compute_summary(load_measurements())
        send_excel_file(
            chat_id,
            caption=f"📊 Laporan Pengukuran Cuaca — Progres {summary['filled_slots']}/{summary['total_slots']} ({summary['completion_pct']}%)",
            token=token,
        )
        return {"ok": True, "cmd": cmd}

    if cmd == "/status":
        cfg = load_config()
        summary = compute_summary(load_measurements())
        send_message(chat_id, format_status_message(cfg, summary), token=token)
        return {"ok": True, "cmd": cmd}

    if cmd == "/lokasi":
        query = text[len(cmd_parts[0]) :].strip()
        if len(query) < 2:
            send_message(chat_id, "Gunakan format: <code>/lokasi Nama Kota</code> (contoh: <code>/lokasi Surabaya</code>)", token=token)
            return {"ok": True, "cmd": cmd}
        results = geocode_city(query)
        if not results:
            send_message(chat_id, f"❌ Kota '{query}' tidak ditemukan.", token=token)
            return {"ok": True, "cmd": cmd}
        best = results[0]
        save_config(
            {
                "location_name": best["name"],
                "latitude": round(best["latitude"], 4),
                "longitude": round(best["longitude"], 4),
                "timezone": best.get("timezone", "Asia/Jakarta"),
            }
        )
        send_message(
            chat_id,
            f"✅ Lokasi diubah ke:\n📍 <b>{best['name']}</b>\n({best['latitude']:.4f}, {best['longitude']:.4f})",
            token=token,
        )
        return {"ok": True, "cmd": cmd}

    if cmd == "/manual":
        # /manual 2026-11-28 07:00 26.5 1011 82 6.2 Cerah Berawan
        if len(cmd_parts) < 8:
            send_message(
                chat_id,
                "Format salah. Contoh:\n<code>/manual 2026-11-28 07:00 26.5 1011 82 6.2 Cerah Berawan</code>",
                token=token,
            )
            return {"ok": True, "cmd": cmd}
        try:
            d_str, slot_str = cmd_parts[1], cmd_parts[2]
            temp_c, pres, hum, wind = cmd_parts[3], cmd_parts[4], cmd_parts[5], cmd_parts[6]
            cond = " ".join(cmd_parts[7:])
            row = update_manual_measurement(
                {
                    "date": d_str,
                    "slot": slot_str,
                    "temp_c": float(temp_c),
                    "pressure_hpa": float(pres),
                    "humidity_pct": float(hum),
                    "wind_kmh": float(wind),
                    "condition": cond,
                    "notes": "Input manual via Telegram",
                }
            )
            cfg = load_config()
            summary = compute_summary(load_measurements())
            send_message(chat_id, "✅ Data manual tersimpan!\n\n" + format_reading_message(row, cfg, summary), token=token)
            send_excel_file(chat_id, caption="📊 Excel diperbarui dengan input manual.", token=token)
        except Exception as exc:
            send_message(chat_id, f"❌ Gagal menyimpan manual: {exc}", token=token)
        return {"ok": True, "cmd": cmd}

    send_message(chat_id, "Perintah tidak dikenali. Ketik /help untuk melihat daftar perintah.", token=token)
    return {"ok": True, "cmd": "unknown"}
