# ============================================================
#  Hemen yedekle (SIMDI_YEDEKLE.bat açar)
# ============================================================
#  Gün/saati beklemeden, ayarlar.json'daki ayarlarla arşivleme yapar:
#    1) ayarları ve neyin taşınacağını gösterir (kuru çalışma ile sayar)
#    2) onay ister (E/H)
#    3) arşivler; ilerleme bu pencerede görünür
#  Zamanlanmış görevi değiştirmez; o kendi gün/saatinde çalışmaya devam eder.
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir.
# ============================================================
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
. (Join-Path $PSScriptRoot 'ayarlar.ps1')
$betik = Join-Path $PSScriptRoot 'outlook_yedekle.ps1'

Write-Host ''
Write-Host '============================================================' -ForegroundColor Cyan
Write-Host '  Outlook Otomatik Yedekleme - HEMEN YEDEKLE' -ForegroundColor Cyan
Write-Host '============================================================' -ForegroundColor Cyan

try { $a = Ayarlari-Oku }
catch { Write-Host "Ayarlar okunamadı: $($_.Exception.Message)" -ForegroundColor Red; exit 1 }

$g = Get-ScheduledTask -TaskName $GOREV_ADI -ErrorAction SilentlyContinue
if ($g -and $g.State -eq 'Running') {
    Write-Host 'Zamanlanmış arşivleme şu an zaten çalışıyor. Bitmesini bekleyin (loglar\calisma.log).' -ForegroundColor Yellow
    exit 0
}

$sinir = Sinir-Tarihi $a (Get-Date)
$neler = if ($a.SaklanacakAy -gt 0) { "$($sinir.ToString('dd.MM.yyyy')) tarihinden eski mailler (son $($a.SaklanacakAy) ay Outlook'ta kalır)" }
         else { 'şu ana kadar gelen tüm mailler' }
Write-Host ''
Write-Host "  Posta kutusu      : $(if ($a.Hesap) { $a.Hesap } else { 'Outlook''un varsayılan hesabı' })"
Write-Host "  Taşınacak         : $neler"
Write-Host "  Arşiv             : $(Join-Path (Hedef-Klasoru $a) "$($a.DosyaAdi).pst") ($($a.LimitGB) GB'ta yeni dosya)"
Write-Host "  Hariç klasörler   : $(if (@($a.HaricKlasorler).Count) { $a.HaricKlasorler -join ', ' } else { 'yok' })"
Write-Host "  Uyarı e-postası   : $(if ($a.UyariAdresi -ieq 'yok') { 'gönderilmez' } elseif ($a.UyariAdresi) { $a.UyariAdresi } else { 'kendi adresiniz' })"
Write-Host '  (Değiştirmek için AYARLAR.bat)' -ForegroundColor Gray
Write-Host ''
Write-Host 'Taşınacak mailler sayılıyor (hiçbir şey taşınmaz)...' -ForegroundColor Gray
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $betik -KuruCalisma | Out-Host
if ($LASTEXITCODE -eq 2) { Write-Host 'Şu an başka bir arşivleme çalışıyor; bitince tekrar deneyin.' -ForegroundColor Yellow; exit 0 }
if ($LASTEXITCODE -ne 0) { Write-Host 'Sayım yapılamadı; ayrıntı yukarıda ve loglar\calisma.log içinde.' -ForegroundColor Red; exit 1 }

Write-Host ''
$cevap = Read-Host 'Arşivleme şimdi başlatılsın mı? (E/H)'
if ($cevap -notmatch '^\s*[EeYy]') { Write-Host 'İptal edildi, hiçbir şey taşınmadı.'; exit 0 }

Write-Host ''
Write-Host 'Arşivleme başladı. Bu pencereyi kapatmayın...' -ForegroundColor Cyan
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $betik | Out-Host
$kod = $LASTEXITCODE
Write-Host ''
if ($kod -eq 0) { Write-Host 'TAMAMLANDI. Arşiv Outlook''ta sol panelde görünür.' -ForegroundColor Green }
elseif ($kod -eq 2) { Write-Host 'YAPILMADI: o sırada başka bir arşivleme (zamanlanmış görev) çalışıyordu. Bitince tekrar deneyin.' -ForegroundColor Yellow }
else { Write-Host "HATA ile bitti (kod $kod). Taşınmayan mailler Outlook'ta duruyor; ayrıntı yukarıda ve loglar\calisma.log içinde." -ForegroundColor Red }
exit $kod
