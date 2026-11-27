# Tracker Pengukuran Cuaca Otomatis & Manual (14 Hari)

Aplikasi dashboard web + auto-fetcher untuk tugas pengukuran cuaca individu selama **14 hari (28 November – 11 Desember)** pada pukul **07:00, 12:00, dan 15:00 WIB**. Bisa dijalankan **lokal di Windows** maupun **online 24/7 di Vercel (Gratis)**.

## Fitur Utama
- **Mode Gabungan (Otomatis + Manual)**: Ambil data cuaca real-time & historis per jam (Suhu, Tekanan Udara, Kelembaban, Kecepatan & Arah Angin, Tutupan Awan, Kondisi Cuaca) via Open-Meteo API, atau klik **Edit** untuk menimpa dengan angka dari aplikasi HP Android (Info BMKG).
- **Auto-Sync Slot (07:00, 12:00, 15:00 WIB)**: Mengisi semua slot yang sudah lewat secara otomatis berdasarkan data jam eksak Open-Meteo tanpa menimpa data manual.
- **Ekspor Siap Makalah**:
  - **Excel (`.xlsx`)**: Tabel 42 pengukuran + rumus rata-rata/min/maks + sheet ringkasan harian & 4 grafik garis Excel.
  - **Grafik PNG (`grafik_cuaca_lengkap.png`)**: 4 panel (Suhu, Tekanan, Kelembaban, Angin) dirender langsung resolusi tinggi di browser.
  - **CSV (`.csv`)**: Data mentah UTF-8.

---

## Deploy ke Vercel (Online 24/7 + Otomatis Ambil Data)

1. **Push folder proyek ini ke repository GitHub Anda** (bisa private/public).
2. Buka [vercel.com](https://vercel.com) → **Add New Project** → pilih repo tersebut → klik **Deploy**.
3. **Hubungkan Database Gratis (Wajib agar data tersimpan permanen di Vercel)**:
   - Di dashboard proyek Vercel → tab **Storage** → **Create Database** → pilih **Upstash Redis** (Free tier) → **Connect to Project**.
   - Ini otomatis menambahkan `UPSTASH_REDIS_REST_URL` & `UPSTASH_REDIS_REST_TOKEN` (atau `KV_REST_API_*`).
   - Lakukan **Redeploy** sekali setelah menghubungkan Redis.
4. **Jadwal Otomatis di Vercel**:
   - File `vercel.json` sudah memasang **Vercel Cron Job** (`0 9 * * *` UTC = **16:00 WIB setiap hari**, 100% gratis di Vercel Hobby) yang memanggil `/api/cron` dan otomatis mengisi 3 slot hari itu (**07:00, 12:00, 15:00 WIB**) menggunakan data jam eksak Open-Meteo!
   - *(Opsional — real-time tepat jam 07:00, 12:00, 15:00 WIB)*: Di GitHub repo Anda → **Settings → Secrets and variables → Actions**, tambahkan secret `VERCEL_APP_URL` (contoh: `https://nama-app.vercel.app`) dan (opsional) `CRON_SECRET`. Workflow `.github/workflows/auto-fetch.yml` akan otomatis memicu `/api/cron` tepat pukul 07:00, 12:00, dan 15:00 WIB!

---

## Cara Menjalankan Lokal (Windows)
1. Klik ganda `start_dashboard.bat` atau jalankan:
   ```powershell
   & "$env:USERPROFILE\.local\bin\uv.exe" run app.py
   ```
   Lalu buka `http://127.0.0.1:5050`.
2. *(Opsional)* Aktifkan Windows Task Scheduler lokal:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\setup_scheduler.ps1
   ```
