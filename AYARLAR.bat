@echo off
REM Outlook Otomatik Yedekleme - ayar penceresini acar (gun, saat,
REM kac ay Outlook'ta kalsin, arsiv sinir GB, hesap, klasor).
REM "Kaydet ve Uygula" ayarlar.json'u yazar ve gorevi yeni gun/saate gore gunceller.
cd /d "%~dp0"
start "" powershell -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%~dp0ayarlar_formu.ps1"
