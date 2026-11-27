@echo off
REM Outlook Otomatik Yedekleme - HEMEN YEDEKLE
REM Gun/saati beklemeden, ayarlardaki kurallarla (kac ay kalsin, haric
REM klasorler, 49 GB sinir ...) arsivleme yapar. Once neyin tasinacagini
REM sayip gosterir ve onay ister. Zamanlanmis gorev aynen devam eder.
chcp 65001 >nul
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0simdi_yedekle.ps1"
echo.
pause
