# Bot Telegram & Dashboard Pengukuran Cuaca (14 Hari)

Sistem **Bot Telegram otomatis + Auto-Update Excel (`.xlsx`) + Dashboard Web** untuk tugas pengukuran cuaca individu selama **14 hari (28 November – 11 Desember)** pada pukul **07:00, 12:00, dan 15:00 WIB**.

## Cara Kerja Bot Telegram
Setiap kali jadwal tiba (07:00, 12:00, 15:00 WIB) atau saat Anda kirim perintah:
1. Bot otomatis mengambil data cuaca (Suhu, Tekanan Udara, Kelembaban, Kecepatan & Arah Angin, Tutupan Awan, Kondisi Cuaca).
2. Bot otomatis memperbarui file **`laporan_pengukuran_cuaca.xlsx`** (lengkap dengan tabel 42 slot, rumus rata-rata/min/maks, & 4 grafik garis).
3. Bot langsung mengirim **ringkasan pesan + file Excel `.xlsx` terbaru** ke chat Telegram Anda!

### Daftar Perintah Bot Telegram
- `/cuaca` — Ambil data cuaca sekarang + kirim file Excel terbaru
- `/sync` — Isi otomatis semua slot (07:00, 12:00, 15:00) yang sudah lewat
- `/excel` — Kirim file `laporan_pengukuran_cuaca.xlsx` terbaru
- `/status` — Lihat progres pengisian & statistik rata-rata
- `/lokasi Bandung` — Ubah kota/kecamatan pengukuran langsung dari Telegram
- `/manual 2026-11-28 07:00 26.5 1011 82 6.2 Cerah Berawan` — Input/edit manual sesuai HP Android

---

## Setup Bot Telegram (2 Menit)
1. Buka **@BotFather** di Telegram → kirim `/newbot` → salin **Bot Token**.
2. Cari Chat ID Anda lewat **@userinfobot** (atau kirim `/start` ke bot Anda setelah berjalan).
3. **Jika deploy di Vercel (24/7 online)**:
   - Di Vercel Project → **Settings → Environment Variables**, tambahkan:
     - `TELEGRAM_BOT_TOKEN` = token dari @BotFather
     - `TELEGRAM_CHAT_ID` = Chat ID Anda
   - Hubungkan **Storage → Upstash Redis (Gratis)** → **Redeploy**.
   - Pasang Webhook sekali saja (buka URL ini di browser):
     ```
     https://api.telegram.org/bot<TOKEN_ANDA>/setWebhook?url=https://<DOMAIN_VERCEL_ANDA>/api/telegram
     ```
   - Untuk kiriman tepat 3× sehari (**07:00, 12:00, 15:00 WIB**), pasang URL `https://<DOMAIN_VERCEL_ANDA>/api/cron?slot=07:00` (dan `12:00`, `15:00`) di **cron-job.org** (gratis) atau pakai **Vercel Cron** bawaan (16:00 WIB otomatis mengisi 3 slot sekaligus).
4. **Jika dijalankan Lokal di Windows**:
   - Salin `.env.example` menjadi `.env`, isi `TELEGRAM_BOT_TOKEN` dan `TELEGRAM_CHAT_ID`.
   - Aktifkan jadwal otomatis 07:00, 12:00, 15:00 (auto-edit `exports/laporan_pengukuran_cuaca.xlsx` + kirim ke Telegram):
     ```powershell
     powershell -ExecutionPolicy Bypass -File .\setup_scheduler.ps1
     ```
   - *(Opsional)* Jalankan bot interaktif lokal:
     ```powershell
     & "$env:USERPROFILE\.local\bin\uv.exe" run telegram_bot.py --poll
     ```
