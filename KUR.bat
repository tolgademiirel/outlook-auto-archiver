@echo off
REM Outlook Otomatik Yedekleme - YENI KULLANICI KURULUMU (yonetici gerekmez)
REM Zip'i once "Tumunu ayikla" ile kalici bir klasore cikarin (zip icinden
REM calistirmayin) ve KURULACAK KULLANICININ KENDI OTURUMUNDA cift tiklayin:
REM   1) on_kontrol.ps1: gereksinimleri kontrol eder (klasik Outlook, posta
REM      hesabi, PST izni, disk ...). EKSIK varsa kurulum DURUR ve ne
REM      yapilacagi yazilir. Rapor: loglar\on_kontrol.txt
REM   2) gorev_kur.ps1: genel ayarlarla gorevi kurar (her Cuma 17:00,
REM      varsayilan Outlook hesabi, tum mail klasorleri, 49 GB)
REM   3) ayar penceresini acar (gun/saat/ay vb. kisisellestirilir)
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo   Outlook Otomatik Yedekleme - Kurulum
echo ============================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0on_kontrol.ps1"
if errorlevel 1 (
    echo.
    echo [DURDU] Eksikler giderilmeden kurulum yapilmadi.
    echo Eksikleri giderip KUR.bat'i tekrar calistirin.
    pause
    exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0gorev_kur.ps1"
if errorlevel 1 (
    echo.
    echo [HATA] Gorev kurulamadi. Yukaridaki mesaja bakin.
    pause
    exit /b 1
)
echo.
echo Kurulum tamam. Ayar penceresi aciliyor; kisisellestirip "Kaydet ve Uygula"ya basin.
echo Beklemeden hemen yedeklemek icin: SIMDI_YEDEKLE.bat
echo (Baslat menusunde "Outlook Yedekleme" yazarak da ulasabilirsiniz.)
call "%~dp0AYARLAR.bat"
echo.
pause
