# ============================================================
#  Outlook Otomatik Yedekleme - görev kurulumu (yönetici gerekmez)
# ============================================================
#  1) Görev Zamanlayıcı'ya "Outlook Otomatik Yedekleme" görevini
#     kurar: ayarlar.json'daki gün ve saatte (varsayılan Cuma 17:00; AYARLAR.bat
#     kaydedince bunu yeniden çalıştırır), oturum açık kullanıcı olarak (Outlook profiline
#     erişebilmesi için), pencere göstermeden. Ayarda UykudanUyandir açıksa
#     bilgisayar o saatte uykudaysa uyandırılır (WakeToRun). Bilgisayar 17:00'de kapalıysa
#     açıldığında kaçırılan çalışmayı yapar (StartWhenAvailable).
#  2) Outlook'un PST boyut sınırını yükseltir. Varsayılan sınırda Outlook
#     PST'ye 47,5 GB'tan sonra veri yazmaz; 49 GB'a kadar dolabilmesi için
#     MaxLargeFileSize = 52,5 GB, WarnLargeFileSize = 49,5 GB yapılır
#     (yalnızca mevcut değer daha küçükse). Outlook yeniden açılınca geçerli olur.
#
#  Kullanım:  ... -File gorev_kur.ps1          (kur / güncelle)
#             ... -File gorev_kur.ps1 -Kaldir  (görevi ve Başlat menüsü kısayollarını sil; KALDIR.bat)
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir.
# ============================================================
param([switch]$Kaldir)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ayarlar.ps1')
$gorevAdi = $GOREV_ADI

if ($AG_YOLU) {
    Write-Host "DURDU: Bu klasör ağ yolundan açılmış ($PSScriptRoot)." -ForegroundColor Red
    Write-Host "Kurulum/ayar, otomasyonun bulunduğu bilgisayarda ve o kullanıcının oturumunda yapılmalı;" -ForegroundColor Red
    Write-Host "aksi halde görev BU bilgisayara ve BU hesaba kurulur (buradaki kendi görevinizin üzerine yazılır)." -ForegroundColor Red
    exit 1
}

if ($Kaldir) {
    if (Get-ScheduledTask -TaskName $gorevAdi -ErrorAction SilentlyContinue) {
        Unregister-ScheduledTask -TaskName $gorevAdi -Confirm:$false
        Write-Host "Görev silindi: $gorevAdi"
    } else { Write-Host "Görev zaten yok: $gorevAdi" }
    $kisayol = Join-Path ([Environment]::GetFolderPath('Programs')) 'Outlook Otomatik Yedekleme'
    if (Test-Path -LiteralPath $kisayol) { Remove-Item -LiteralPath $kisayol -Recurse -Force; Write-Host 'Başlat menüsü kısayolları silindi.' }
    Write-Host ''
    Write-Host 'Otomatik arşivleme durduruldu. Arşiv dosyalarınıza (.pst) dokunulmadı; Outlook''ta görünmeye devam eder.'
    Write-Host "İsterseniz bu klasörü de silebilirsiniz: $PSScriptRoot"
    exit 0
}

# ---- 0a) Klasör izinleri (bkz. ayarlar.ps1 "Klasör izinleri") -------------------------------
# Görev bu klasördeki betiği HER HAFTA bu kullanıcının hesabıyla çalıştırır. D:\ ve C:\ altındaki
# klasörler varsayılan olarak "Authenticated Users: Değiştirme" devralır; o zaman bilgisayarda oturum
# açan başka biri betiği değiştirebilir ya da üst klasörün adını değiştirip aynı yola sahte betik
# koyabilirdi. Bu yüzden: klasör ÖZEL yapılır, üst klasörler silinmeye/yeniden adlandırmaya karşı
# korunur. BAŞARISIZSA GÖREV KURULMAZ (gevşek izinle çalışan görev açık bırakır).
$sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
try {
    $korunan = Ust-Klasorleri-Koru $PSScriptRoot $sid
    foreach ($u in $korunan) { Write-Host "Üst klasör korundu (başkaları okuyabilir, değiştiremez/silemez): $u" }
    Klasoru-Ozel-Yap $PSScriptRoot $sid
    Write-Host 'Klasör izinleri: yalnızca bu kullanıcı, SYSTEM ve Yöneticiler (başkaları okuyamaz/değiştiremez).'
} catch {
    Write-Host "DURDU: Klasör izinleri ayarlanamadı: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Güvenlik için görev KURULMADI. Klasörü kendi kullanıcınızla oluşturduğunuz bir yere (ör. C:\OTOMASYONLAR) taşıyıp tekrar deneyin veya BT ekibine başvurun.' -ForegroundColor Red
    exit 1
}
# ---- 0b) Klasik Outlook var mı? (Yeni Outlook / web Outlook'ta otomasyon arayüzü yoktur) ----
if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Outlook.Application')) {
    Write-Host "DİKKAT: Bu bilgisayarda klasik Outlook (masaüstü, Office) bulunamadı. Otomasyon yalnızca klasik Outlook ile çalışır; 'Yeni Outlook' açıksa sağ üstten klasik Outlook'a geçin." -ForegroundColor Yellow
}

# ---- 1) Görev ----------------------------------------------------------------
$betik = Join-Path $PSScriptRoot 'outlook_yedekle.ps1'
# Ekranda HİÇBİR pencere görünmesin: "powershell -WindowStyle Hidden" açılışta kısa bir pencere
# gösterir, Windows 11'de varsayılan terminal Windows Terminal ise pencereyi tamamen açar.
# conhost.exe --headless konsolu hiç pencere oluşturmadan çalıştırır (Windows 10 1809+).
$psArg = "-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$betik`""
$conhost = Join-Path $env:WINDIR 'System32\conhost.exe'
# Tam yol: çıplak 'powershell.exe' önce görevin çalışma klasöründe aranır (oraya konmuş sahte exe çalışırdı)
$psExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
if ([Environment]::OSVersion.Version.Build -ge 17763 -and (Test-Path $conhost)) {
    $eylem = New-ScheduledTaskAction -Execute $conhost -Argument "--headless `"$psExe`" $psArg" -WorkingDirectory $PSScriptRoot
} else {
    $eylem = New-ScheduledTaskAction -Execute $psExe -Argument $psArg -WorkingDirectory $PSScriptRoot
}
# Dosyalar e-posta/Teams/indirme ile geldiyse Windows "internetten geldi" işareti koyar; kaldır
Get-ChildItem -LiteralPath $PSScriptRoot -File -Force | Unblock-File -ErrorAction SilentlyContinue
# Klasör başka bir kullanıcıdan kopyalandıysa onun ayarları kullanılmaz (yedeğe alınır)
$yabanci = Yabanci-Ayari-Kaldir
if ($yabanci) { Write-Host "Başka kullanıcıya ait ayarlar.json bulundu; kullanılmadı, yedeğe alındı: $(Split-Path $yabanci -Leaf)" -ForegroundColor Yellow }
$ayar  = Ayarlari-Oku
if (-not (Test-Path -LiteralPath $AYAR_DOSYASI)) { Ayarlari-Yaz $ayar; Write-Host "ayarlar.json bu kullanıcı ($BU_KULLANICI) için varsayılanlarla oluşturuldu" }
$tetik = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $GUNLER[$ayar.Gun] -At $ayar.Saat
$gAyar = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Hours 12) -MultipleInstances IgnoreNew -WakeToRun:([bool]$ayar.UykudanUyandir)
# WindowsIdentity: etki alanı, yerel ve Azure AD (AzureAD\ad) hesaplarında doğru kullanıcı adı
$kim   = New-ScheduledTaskPrincipal -UserId ([Security.Principal.WindowsIdentity]::GetCurrent().Name) -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName $gorevAdi -Action $eylem -Trigger $tetik -Settings $gAyar -Principal $kim -Force `
    -Description "Her $($ayar.Gun) $($ayar.Saat): Outlook maillerini archive*.pst içine arşivler ($($ayar.LimitGB) GB'ta yeni dosya). Ayarlar: $AYAR_DOSYASI (AYARLAR.bat)" | Out-Null
$g = Get-ScheduledTask -TaskName $gorevAdi
Write-Host ("Görev kuruldu: {0} | durum: {1} | sonraki çalışma: {2} | uykudan uyandır: {3}" -f $gorevAdi, $g.State, (Get-ScheduledTaskInfo -TaskName $gorevAdi).NextRunTime, $(if ($g.Settings.WakeToRun) { 'evet' } else { 'hayır' }))
if ($ayar.UykudanUyandir) {
    $u = Uyandirma-Durumu
    Write-Host ("Güç planı uyandırma zamanlayıcıları: prizde {0}{1}" -f $u.Prizde, $(if ($u.Pil) { ", pilde $($u.Pilde)" } else { '' }))
    $yol = "Denetim Masası > Güç Seçenekleri > Plan ayarlarını değiştir > Gelişmiş güç ayarları > Uyku > 'Uyandırma zamanlayıcılarına izin ver' = Etkinleştir"
    if ($u.Prizde -ne 'açık') {
        Write-Host "DİKKAT: Güç planında uyandırma kapalı; bilgisayar uykudan uyandırılamaz. Açmak için: $yol" -ForegroundColor Yellow
    } elseif ($u.Pil -and $u.Pilde -ne 'açık') {
        Write-Host "DİKKAT: Bilgisayar yalnızca PRİZE TAKILIYKEN uyandırılabilir (pildeyken izin yok). Pilde de istenirse: $yol (Pilde)" -ForegroundColor Yellow
    }
}

# ---- 2) PST boyut sınırı -----------------------------------------------------
# (outlook_yedekle.ps1 de her çalışmada aynısını kontrol eder; uzaktan kurulumda da işlenir)
$degisen = Pst-Sinirini-Yukselt
if ($degisen.Count) { $degisen | ForEach-Object { Write-Host "PST sınırı: $_" } } else { Write-Host 'PST sınırı zaten yükseltilmiş, değiştirilmedi.' }
$pol = (Get-ItemProperty -Path 'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\PST' -ErrorAction SilentlyContinue)
if ($pol -and ($pol.MaxLargeFileSize -or $pol.WarnLargeFileSize)) {
    Write-Host "DİKKAT: Grup ilkesi PST sınırını belirliyor (Policies anahtarı); yukarıdaki ayar onu geçemez." -ForegroundColor Yellow
}

# ---- 3) Sade klasör ----------------------------------------------------------
# Kullanıcı yalnızca KUR / AYARLAR / SIMDI_YEDEKLE / KALDIR ve belgeyi görsün; diğer dosyalar gizlenir (bkz. ayarlar.ps1)
Klasoru-Sadelestir $PSScriptRoot
Write-Host 'Klasör sadeleştirildi: görünenler KUR.bat, AYARLAR.bat, SIMDI_YEDEKLE.bat, KALDIR.bat ve README.md (diğer dosyalar gizli, çalışmaya etkisi yok).'

# ---- 4) Başlat menüsü kısayolları ---------------------------------------------
# Kullanıcı klasörü aramadan Başlat menüsünden "Outlook Otomatik Yedekleme" yazarak ulaşsın
try {
    $kisayol = Join-Path ([Environment]::GetFolderPath('Programs')) 'Outlook Otomatik Yedekleme'
    New-Item -ItemType Directory -Force -Path $kisayol | Out-Null
    $kabuk = New-Object -ComObject WScript.Shell
    foreach ($k in @(@('Ayarlar', 'AYARLAR.bat'), @('Şimdi Yedekle', 'SIMDI_YEDEKLE.bat'), @('Kaldır', 'KALDIR.bat'))) {
        $lnk = $kabuk.CreateShortcut((Join-Path $kisayol "Outlook Yedekleme - $($k[0]).lnk"))
        $lnk.TargetPath = Join-Path $PSScriptRoot $k[1]
        $lnk.WorkingDirectory = $PSScriptRoot
        $lnk.IconLocation = "$env:WINDIR\System32\shell32.dll,$(@{ 'Ayarlar' = 314; 'Şimdi Yedekle' = 238; 'Kaldır' = 131 }[$k[0]])"
        $lnk.Save()
    }
    $lnk = $kabuk.CreateShortcut((Join-Path $kisayol 'Outlook Yedekleme - Klasörü Aç.lnk'))
    $lnk.TargetPath = $PSScriptRoot; $lnk.Save()
    Write-Host "Başlat menüsüne kısayollar eklendi: Outlook Yedekleme - Ayarlar / Şimdi Yedekle / Kaldır"
} catch { Write-Host "Başlat menüsü kısayolları eklenemedi (önemli değil): $($_.Exception.Message)" -ForegroundColor Yellow }
