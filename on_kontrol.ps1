# ============================================================
#  Kurulum öncesi ön kontrol (KUR.bat önce bunu çalıştırır)
# ============================================================
#  Bu otomasyon ek program (Python, kütüphane vb.) GEREKTİRMEZ; Windows'un
#  kendi PowerShell'i ve Görev Zamanlayıcı'sı ile çalışır. Gereken tek
#  uygulama hesabı kurulu KLASİK Outlook'tur. Bu betik tüm gereksinimleri
#  tek tek kontrol eder ve sonucu ekrana ve loglar\on_kontrol.txt'ye yazar.
#
#  Sonuç:  [TAMAM]  sorun yok
#          [UYARI]  çalışır ama dikkat edilmeli
#          [EKSİK]  kurulum yapılamaz; "Ne yapmalı" satırındaki adım uygulanmalı
#  Çıkış kodu: 0 = kurulabilir, 1 = en az bir EKSİK var
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir.
# ============================================================
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$logKlasoru = Join-Path $PSScriptRoot 'loglar'
New-Item -ItemType Directory -Force -Path $logKlasoru | Out-Null
$rapor = Join-Path $logKlasoru 'on_kontrol.txt'
$satirlar = New-Object System.Collections.Generic.List[string]
$eksik = 0; $uyari = 0

function Sonuc([string]$durum, [string]$konu, [string]$detay, [string]$cozum = '') {
    $renk = @{ 'TAMAM' = 'Green'; 'UYARI' = 'Yellow'; 'EKSİK' = 'Red' }[$durum]
    if ($durum -eq 'EKSİK') { $script:eksik++ } elseif ($durum -eq 'UYARI') { $script:uyari++ }
    $s = ('[{0}] {1}: {2}' -f $durum, $konu, $detay)
    Write-Host $s -ForegroundColor $renk
    $satirlar.Add($s)
    if ($cozum -and $durum -ne 'TAMAM') {
        Write-Host "        Ne yapmalı: $cozum" -ForegroundColor Gray
        $satirlar.Add("        Ne yapmalı: $cozum")
    }
}

Write-Host ''
Write-Host "Ön kontrol - $env:COMPUTERNAME / $env:USERDOMAIN\$env:USERNAME - $(Get-Date -Format 'dd.MM.yyyy HH:mm')"
Write-Host ('-' * 70)

. (Join-Path $PSScriptRoot 'ayarlar.ps1')

# 0) Yönetici olarak mı çalıştırıldı? (görev o zaman yanlış hesaba kurulabilir)
$yonetici = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($yonetici) { Sonuc 'UYARI' 'Çalıştıran' "$env:USERDOMAIN\$env:USERNAME (YÖNETİCİ olarak)" 'KUR.bat''ı "Yönetici olarak çalıştır" ile değil, arşivlenecek kullanıcının kendi oturumunda normal çift tıklamayla çalıştırın. Görev bu kullanıcı adına kurulur.' }
else { Sonuc 'TAMAM' 'Çalıştıran' "$env:USERDOMAIN\$env:USERNAME (görev bu kullanıcı adına kurulur)" }

# 1) Windows
$os = Get-CimInstance Win32_OperatingSystem
$build = [int]$os.BuildNumber
if ($build -ge 10240) { Sonuc 'TAMAM' 'Windows' "$($os.Caption) (sürüm $build)" }
else { Sonuc 'EKSİK' 'Windows' "$($os.Caption) (sürüm $build)" 'Windows 10 veya 11 gerekir.' }

# 2) PowerShell
$psv = $PSVersionTable.PSVersion
if ($psv.Major -ge 5) { Sonuc 'TAMAM' 'PowerShell' "$psv" }
else { Sonuc 'EKSİK' 'PowerShell' "$psv" 'Windows PowerShell 5.1 gerekir (Windows 10/11 ile birlikte gelir; Windows Update çalıştırın).' }

# 3) Görev Zamanlayıcı komutları
if (Get-Command Register-ScheduledTask -ErrorAction SilentlyContinue) { Sonuc 'TAMAM' 'Görev Zamanlayıcı' 'kullanılabilir' }
else { Sonuc 'EKSİK' 'Görev Zamanlayıcı' 'ScheduledTasks modülü yok' 'Windows 10/11''in standart bileşenidir; BT ekibine bildirin.' }

# 4) Klasik Outlook kurulu mu?
$exe = $null
try { $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE' -ErrorAction Stop).'(default)' } catch {}
$com = Test-Path 'Registry::HKEY_CLASSES_ROOT\Outlook.Application'
if ($com -and $exe -and (Test-Path -LiteralPath $exe)) {
    $ver = (Get-Item -LiteralPath $exe).VersionInfo.ProductVersion
    Sonuc 'TAMAM' 'Klasik Outlook' "kurulu ($ver)"
} else {
    Sonuc 'EKSİK' 'Klasik Outlook' 'bulunamadı' 'Microsoft 365 / Office masaüstü uygulamalarını (Outlook dahil) kurun. "Yeni Outlook" ve web Outlook ile çalışmaz.'
}

# 5) Yeni Outlook varsayılan mı?
$yeni = $null
foreach ($k in 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Preferences', 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Options\General') {
    try { $v = (Get-ItemProperty $k -ErrorAction Stop).UseNewOutlook; if ($null -ne $v) { $yeni = $v } } catch {}
}
if ($yeni -eq 1) { Sonuc 'UYARI' 'Yeni Outlook' 'kullanıcı "Yeni Outlook"a geçmiş' 'Outlook''u açıp sağ üstteki "Yeni Outlook" anahtarını kapatarak klasik Outlook''a dönün.' }
else { Sonuc 'TAMAM' 'Yeni Outlook' 'klasik Outlook kullanılıyor' }

# 6) Outlook profili (posta hesabı) var mı?
$profil = @()
foreach ($v in '16.0', '15.0') {
    $p = "HKCU:\Software\Microsoft\Office\$v\Outlook\Profiles"
    if (Test-Path $p) { $profil += @(Get-ChildItem $p | ForEach-Object PSChildName) }
}
if ($profil.Count) { Sonuc 'TAMAM' 'Outlook profili' ($profil -join ', ') }
else { Sonuc 'EKSİK' 'Outlook profili' 'bu kullanıcıda kurulu posta hesabı yok' 'Bu kullanıcının oturumunda Outlook''u bir kez açıp posta hesabını kurun, sonra KUR.bat''ı tekrar çalıştırın.' }

# 7) Outlook gerçekten yanıt veriyor mu, hangi hesap? (ayrı süreçte, 90 sn zaman aşımı)
if ($com -and $profil.Count) {
    # %TEMP% KULLANILMAZ: noktalı kullanıcı adlarında (ad.soyad) Windows %TEMP%'i 8.3 kısa yol
    # (C:\Users\AD~1.SOY\...) olarak verir; kısa adlar kapalı diskte bu yol yoktur ve betik dururdu.
    # Otomasyonun kendi loglar klasörü kullanılır.
    $cikti = Join-Path $logKlasoru ("oaa_kontrol_" + [guid]::NewGuid().ToString('N') + '.txt')
    $env:OAA_CIKTI = $cikti      # yol komut metnine gömülmez (kullanıcı adında ' olsa da bozulmaz)
    $komut = "`$ErrorActionPreference='Stop'; try { `$ns=(New-Object -ComObject Outlook.Application).GetNamespace('MAPI'); `$d=`$ns.DefaultStore; [IO.File]::WriteAllText(`$env:OAA_CIKTI, 'OK|' + `$d.DisplayName + '|' + `$d.ExchangeStoreType, [Text.Encoding]::UTF8) } catch { [IO.File]::WriteAllText(`$env:OAA_CIKTI, 'HATA|' + `$_.Exception.Message, [Text.Encoding]::UTF8) }"
    $p = Start-Process powershell.exe -PassThru -NoNewWindow -ArgumentList @('-NoProfile', '-NonInteractive', '-Command', $komut)
    if (-not $p.WaitForExit(90000)) {
        try { $p.Kill() } catch {}
        Sonuc 'UYARI' 'Outlook bağlantısı' '90 sn içinde yanıt vermedi' 'Outlook''u açın; parola/oturum açma penceresi varsa tamamlayın, sonra KUR.bat''ı tekrar çalıştırın.'
    } else {
        $r = if (Test-Path -LiteralPath $cikti) { [IO.File]::ReadAllText($cikti, [Text.Encoding]::UTF8) } else { 'HATA|sonuç alınamadı' }
        try { Remove-Item -LiteralPath $cikti -Force -ErrorAction Stop } catch {}
        $parca = $r -split '\|'
        if ($parca[0] -eq 'OK') { Sonuc 'TAMAM' 'Outlook bağlantısı' "varsayılan posta kutusu: $($parca[1])" }
        else { Sonuc 'EKSİK' 'Outlook bağlantısı' $parca[1] 'Outlook''u açıp hatasız çalıştığını kontrol edin; "Yeni Outlook" açıksa klasik Outlook''a dönün.' }
    }
}

# 8) PST kullanımı ilkeyle engellenmiş mi?
$engel = $false
foreach ($k in 'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook', 'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\PST',
               'HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Outlook', 'HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Outlook\PST') {
    try { $o = Get-ItemProperty $k -ErrorAction Stop; if ($o.DisablePST -eq 1 -or $o.PSTDisableGrow -eq 1) { $engel = $true } } catch {}
}
if ($engel) { Sonuc 'EKSİK' 'PST izni' 'şirket ilkesi PST oluşturmayı/büyütmeyi engelliyor' 'BT ekibinden bu kullanıcı için PST izni isteyin (DisablePST / PSTDisableGrow).' }
else { Sonuc 'TAMAM' 'PST izni' 'engel yok' }

# 8b) "Çıkarken Silinmiş Öğeler klasörlerini boşalt": arşivlenen silinmiş öğeler PST'nin Silinmiş Öğeler'ine yazılır
$bosalt = $null
foreach ($k in 'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\Preferences', 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Preferences') {
    try { $v = (Get-ItemProperty $k -ErrorAction Stop).EmptyTrash; if ($null -ne $v -and $null -eq $bosalt) { $bosalt = $v } } catch {}
}
if ($bosalt -eq 1) { Sonuc 'UYARI' 'Silinmiş Öğeler' 'Outlook her kapanışta Silinmiş Öğeler klasörlerini boşaltıyor' 'Arşivdeki Silinmiş Öğeler de her kapanışta kalıcı boşalır. Dosya > Seçenekler > Gelişmiş > "Çıkarken Silinmiş Öğeler klasörlerini boşalt" işaretini kaldırın.' }
else { Sonuc 'TAMAM' 'Silinmiş Öğeler' 'çıkışta otomatik boşaltma kapalı' }

# 9) Arşiv klasörü yazılabilir mi, yeterli yer var mı? (ayardaki / varsayılan klasör)
$hedef = $(try { Hedef-Klasoru (Ayarlari-Oku) } catch { Hedef-Klasoru @{ HedefKlasor = '' } })
try {
    New-Item -ItemType Directory -Force -Path $hedef | Out-Null
    $deneme = Join-Path $hedef ('.yazma_testi_' + [guid]::NewGuid().ToString('N'))
    [IO.File]::WriteAllText($deneme, 'test'); Remove-Item -LiteralPath $deneme -Force
    $disk = Get-PSDrive -Name ($hedef.Substring(0, 1))
    $bosGB = [math]::Round($disk.Free / 1GB, 1)
    if ($hedef -match 'OneDrive') { Sonuc 'UYARI' 'Arşiv klasörü' "$hedef (OneDrive içinde)" 'PST dosyaları OneDrive''da eşitlemede bozulabilir; AYARLAR.bat''tan yerel bir klasör seçin veya Arşiv klasörü alanını boş bırakın.' }
    elseif ($bosGB -lt 10) { Sonuc 'UYARI' 'Arşiv klasörü' "$hedef - boş alan $bosGB GB" 'Arşiv dosyası 49 GB''a kadar büyüyebilir; diskte yer açın veya AYARLAR.bat''tan başka bir disk seçin.' }
    else { Sonuc 'TAMAM' 'Arşiv klasörü' "$hedef - boş alan $bosGB GB" }
} catch { Sonuc 'EKSİK' 'Arşiv klasörü' "$hedef yazılamıyor: $($_.Exception.Message)" 'Klasör izinlerini kontrol edin veya AYARLAR.bat''tan başka bir klasör seçin.' }

# 10) Kurulum klasörünün yeri
if ($PSScriptRoot -match '\\AppData\\Local\\Temp\\|\.zip\\') { Sonuc 'EKSİK' 'Kurulum klasörü' "$PSScriptRoot (zip içinden / geçici klasör)" 'Zip''e sağ tıklayıp "Tümünü ayıkla" ile kalıcı bir klasöre çıkarın (örn. C:\OTOMASYONLAR) ve KUR.bat''ı oradan çalıştırın.' }
elseif ($PSScriptRoot -match 'OneDrive|^\\\\') { Sonuc 'UYARI' 'Kurulum klasörü' "$PSScriptRoot (OneDrive / ağ klasörü)" 'Yerel bir klasöre (örn. C:\OTOMASYONLAR) kopyalayıp oradan kurun.' }
else { Sonuc 'TAMAM' 'Kurulum klasörü' $PSScriptRoot }

# 11) Uykudan uyandırma (bilgi)
try {
    $deger = @((powercfg /q SCHEME_CURRENT SUB_SLEEP RTCWAKE) -match '0x[0-9a-fA-F]{8}\s*$' | ForEach-Object { [Convert]::ToInt32(($_ -replace '.*0x', ''), 16) })
    $pil = [bool](Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue)
    if ($deger.Count -ge 2 -and $deger[-2] -eq 1 -and (-not $pil -or $deger[-1] -eq 1)) { Sonuc 'TAMAM' 'Uykudan uyandırma' 'güç planı izin veriyor' }
    elseif ($deger.Count -ge 2 -and $deger[-2] -eq 1) { Sonuc 'UYARI' 'Uykudan uyandırma' 'yalnızca prizdeyken (pildeyken kapalı)' 'İsteğe bağlı: Güç Seçenekleri > Gelişmiş > Uyku > Uyandırma zamanlayıcılarına izin ver > Pilde: Etkinleştir.' }
    else { Sonuc 'UYARI' 'Uykudan uyandırma' 'güç planında kapalı' 'İsteğe bağlı: Güç Seçenekleri > Gelişmiş > Uyku > Uyandırma zamanlayıcılarına izin ver: Etkinleştir. Kapalıysa görev bilgisayar uyanınca çalışır.' }
} catch { Sonuc 'UYARI' 'Uykudan uyandırma' 'okunamadı' '' }

Write-Host ('-' * 70)
$ozet = if ($eksik) { "SONUÇ: $eksik EKSİK var - kurulum yapılmadı. Yukarıdaki 'Ne yapmalı' adımlarını uygulayıp KUR.bat'ı tekrar çalıştırın." }
        elseif ($uyari) { "SONUÇ: kurulabilir ($uyari uyarı var, yukarıya bakın)." }
        else { 'SONUÇ: her şey hazır.' }
Write-Host $ozet -ForegroundColor $(if ($eksik) { 'Red' } elseif ($uyari) { 'Yellow' } else { 'Green' })
$satirlar.Insert(0, "Ön kontrol - $env:COMPUTERNAME / $env:USERDOMAIN\$env:USERNAME - $(Get-Date -Format 'dd.MM.yyyy HH:mm')")
$satirlar.Add($ozet)
[IO.File]::WriteAllLines($rapor, $satirlar, (New-Object Text.UTF8Encoding $true))
Write-Host "Rapor: $rapor"
Write-Host ''
exit $(if ($eksik) { 1 } else { 0 })
