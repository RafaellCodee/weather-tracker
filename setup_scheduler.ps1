# Daftar 3 jadwal otomatis di Windows Task Scheduler (07:00, 12:00, 15:00)
# Setiap jadwal akan otomatis ambil data cuaca, update file Excel (exports/laporan_pengukuran_cuaca.xlsx),
# dan mengirim laporan + file Excel ke Telegram Anda (jika .env sudah diisi).

$ProjectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$UvPath = Join-Path $env:USERPROFILE ".local\bin\uv.exe"

if (-not (Test-Path $UvPath)) {
    Write-Error "uv.exe tidak ditemukan di $UvPath"
    exit 1
}

$Slots = @(
    @{ Name = "WeatherTracker_0700"; Time = "07:00" },
    @{ Name = "WeatherTracker_1200"; Time = "12:00" },
    @{ Name = "WeatherTracker_1500"; Time = "15:00" }
)

foreach ($s in $Slots) {
    $Action = New-ScheduledTaskAction `
        -Execute $UvPath `
        -Argument "run --project `"$ProjectDir`" `"$ProjectDir\telegram_bot.py`" --send --slot $($s.Time)" `
        -WorkingDirectory $ProjectDir

    $Trigger = New-ScheduledTaskTrigger -Daily -At $s.Time
    $Settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries

    Register-ScheduledTask `
        -TaskName $s.Name `
        -Action $Action `
        -Trigger $Trigger `
        -Settings $Settings `
        -Description "Bot Telegram cuaca otomatis ($($s.Time)) + auto-update Excel" `
        -Force | Out-Null

    Write-Host "[OK] Terdaftar: $($s.Name) setiap hari pukul $($s.Time)" -ForegroundColor Green
}

Write-Host "`nSemua jadwal aktif! Untuk menghapus setelah 11 Desember, jalankan:" -ForegroundColor Cyan
Write-Host "  Unregister-ScheduledTask -TaskName WeatherTracker_* -Confirm:`$false"
