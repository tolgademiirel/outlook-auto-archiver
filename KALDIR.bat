@echo off
REM Outlook Auto Archiver - KALDIRMA
REM Zamanlanmis gorevi ve Baslat menusu kisayollarini siler.
REM Arsiv dosyalarina (.pst), maillere ve Outlook ayarlarina dokunmaz.
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo   Outlook Auto Archiver - Kaldirma
echo ============================================================
choice /C EH /M "Otomatik arsivleme kaldirilsin mi (E = evet, H = hayir)"
if errorlevel 2 exit /b 0
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0gorev_kur.ps1" -Kaldir
echo.
pause
