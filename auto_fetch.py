from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from weather_core import DATA_DIR, ensure_dirs, record_auto_measurement


def append_log(message: str) -> None:
    ensure_dirs()
    log_path = DATA_DIR / "auto_fetch.log"
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with log_path.open("a", encoding="utf-8") as f:
        f.write(f"[{ts}] {message}\n")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Ambil data cuaca otomatis untuk jadwal pengukuran 07:00, 12:00, 15:00."
    )
    parser.add_argument("--date", help="Tanggal target (YYYY-MM-DD), default hari ini")
    parser.add_argument("--slot", choices=["07:00", "12:00", "15:00"], help="Jam pengukuran")
    parser.add_argument(
        "--force",
        action="store_true",
        help="Timpa data meskipun slot sudah diisi manual",
    )
    args = parser.parse_args()

    try:
        res = record_auto_measurement(
            target_date=args.date,
            target_slot=args.slot,
            force=args.force,
        )
        row = res["row"]
        msg = (
            f"{res['status'].upper()} | {row['date']} {row['slot']} | "
            f"Suhu={row['temp_c']}°C, Tekanan={row['pressure_hpa']} hPa, "
            f"Kelembaban={row['humidity_pct']}%, Angin={row['wind_kmh']} km/jam ({row['condition']})"
        )
        print(msg)
        append_log(msg)
    except Exception as exc:
        err = f"ERROR | {exc}"
        print(err)
        append_log(err)
        raise SystemExit(1)


if __name__ == "__main__":
    main()
