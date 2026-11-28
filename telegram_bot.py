from __future__ import annotations

import argparse
import time

import requests

from telegram_core import (
    get_telegram_config,
    handle_telegram_update,
    run_scheduled_telegram_report,
)


def set_webhook(webhook_url: str) -> None:
    token, _ = get_telegram_config()
    if not token:
        raise SystemExit("ERROR: TELEGRAM_BOT_TOKEN belum diatur di .env atau environment.")
    resp = requests.post(
        f"https://api.telegram.org/bot{token}/setWebhook",
        json={"url": webhook_url},
        timeout=20,
    )
    resp.raise_for_status()
    print("setWebhook:", resp.json())


def run_polling() -> None:
    token, _ = get_telegram_config()
    if not token:
        raise SystemExit("ERROR: TELEGRAM_BOT_TOKEN belum diatur di .env atau environment.")
    # Ensure webhook is removed before polling
    requests.post(f"https://api.telegram.org/bot{token}/deleteWebhook", timeout=15)
    print("🤖 Bot Telegram berjalan dalam mode polling (tekan Ctrl+C untuk berhenti)...")
    offset = 0
    while True:
        try:
            resp = requests.get(
                f"https://api.telegram.org/bot{token}/getUpdates",
                params={"timeout": 30, "offset": offset},
                timeout=35,
            )
            data = resp.json()
            for upd in data.get("result", []):
                offset = upd["update_id"] + 1
                handle_telegram_update(upd)
        except KeyboardInterrupt:
            print("\nBot dihentikan.")
            break
        except Exception as exc:
            print(f"[WARN] Polling error: {exc}")
            time.sleep(3)


def main() -> None:
    parser = argparse.ArgumentParser(description="Bot Telegram Pengukuran Cuaca & Auto-Update Excel")
    parser.add_argument("--send", action="store_true", help="Ambil data cuaca, update Excel, dan kirim ke Telegram")
    parser.add_argument("--date", help="Tanggal target (YYYY-MM-DD), default hari ini")
    parser.add_argument("--slot", choices=["07:00", "12:00", "15:00"], help="Jam pengukuran")
    parser.add_argument("--poll", action="store_true", help="Jalankan bot Telegram interaktif secara lokal (long polling)")
    parser.add_argument("--set-webhook", metavar="URL", help="Pasang Webhook Telegram ke URL Vercel (mis. https://app.vercel.app/api/telegram)")
    args = parser.parse_args()

    if args.set_webhook:
        set_webhook(args.set_webhook)
        return

    if args.poll:
        run_polling()
        return

    # Default or --send: fetch weather + update Excel + send to Telegram
    res = run_scheduled_telegram_report(target_date=args.date, target_slot=args.slot, send_excel=True)
    print("RESULT:", res)


if __name__ == "__main__":
    main()
