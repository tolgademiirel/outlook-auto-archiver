# ============================================================
#  Ortak ayar okuma/yazma (dot-source: . "$PSScriptRoot\ayarlar.ps1")
# ============================================================
#  Ayarlar ayarlar.json dosyasındadır. En kolay değiştirme yolu AYARLAR.bat
#  (pencere açar, kaydedince görevi de günceller). Not Defteri ile elle de
#  değiştirilebilir; o zaman AYARLAR.bat açılıp "Kaydet ve Uygula"ya basılmalı
#  ki gün/saat değişikliği Görev Zamanlayıcı'ya işlensin. SaklanacakAy, LimitGB,
#  Hesap, HedefKlasor ve DosyaAdi her çalışmada dosyadan okunur, ayrıca
#  uygulamak gerekmez.
#
#  Alanlar:
#    Gun           Pazartesi | Salı | Çarşamba | Perşembe | Cuma | Cumartesi | Pazar
#    Saat          "17:00" (24 saat)
#    SaklanacakAy  Son kaç ayın maili Outlook'ta kalsın. 0 = hepsi arşivlenir.
#                  Örnek 2: 20.10.2026 Cuma'da 20.08.2026'dan eski mailler arşivlenir.
#    LimitGB       Bir arşiv dosyasının en fazla boyutu (1-49). Dolunca "archive 2" ...
#    Hesap         Posta kutusu (ör. ad.soyad@ornek.com). Boş = Outlook'un varsayılan hesabı.
#    HedefKlasor   Arşiv klasörü. Boş = Belgeler\Outlook Dosyaları
#    DosyaAdi      Arşiv dosyasının adı (archive -> archive.pst, archive 2.pst ...)
#    UykudanUyandir true = bilgisayar o gün/saatte uykudaysa (veya hazırda bekletmedeyse)
#                  Windows onu uyandırır. Tamamen kapalı bilgisayar uyandırılamaz; güç
#                  planında "Uyandırma zamanlayıcılarına izin ver" açık olmalıdır.
#    HaricKlasorler Arşivlenmeyecek klasörler (alt klasörleriyle); varsayılan boş = hepsi. Posta kutusundaki
#                  yoluyla yazılır: ["Arşiv", "Projeler\\Eski"]
#                  (JSON'da \ iki kez yazılır; AYARLAR.bat'ta tek \ ve ; ile ayrılır)
#    UyariAdresi   Hata/dikkat e-postalarının gideceği adres(ler) (; ile ayrılır).
#                  Boş = kullanıcının kendi Outlook adresi. "yok" = e-posta gönderilmez.
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir.
# ============================================================

$AYAR_DOSYASI = Join-Path $PSScriptRoot 'ayarlar.json'
# Klasör ağ yolundan (\\bilgisayar\C$\...) açıldıysa: görev/ayar KAYDEDİLMEZ. Aksi halde
# başka bir bilgisayarın ayarları, açan kişinin bilgisayarına ve hesabına kurulurdu
# (aynı görev adı -> açan kişinin kendi görevinin üzerine yazılırdı).
$AG_YOLU = $PSScriptRoot -like '\\*'

# ---- Klasör izinleri -------------------------------------------------------------
# Görev bu klasördeki betiği her hafta kullanıcının hesabıyla çalıştırır ve PST'ler tüm posta
# kutusunu içerir. Başka bir yerel kullanıcı (1) betiği değiştirememeli, (2) bir ÜST klasörün
# adını değiştirip aynı yola sahte betik koyamamalı, (3) PST'leri okuyamamalı.
# "Geniş" gruplar: Everyone, Authenticated Users, INTERACTIVE, Users.
$GENIS_SIDLER = @('S-1-1-0', 'S-1-5-11', 'S-1-5-4', 'S-1-5-32-545')
$YAZMA_MASKESI = [int]([Security.AccessControl.FileSystemRights]'WriteData, AppendData, WriteExtendedAttributes, WriteAttributes, Delete, DeleteSubdirectoriesAndFiles, ChangePermissions, TakeOwnership') -bor 0x40000000 -bor 0x10000000   # + GENERIC_WRITE, GENERIC_ALL

# Klasörde geniş gruplara yazma/silme izni var mı? (dönüş: izinli SID'lerin listesi)
function Genis-Yazma-Izni([string]$yol) {
    $acl = Get-Acl -LiteralPath $yol
    @($acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]) | Where-Object {
        $_.AccessControlType -eq 'Allow' -and $GENIS_SIDLER -contains $_.IdentityReference.Value -and
        (([int]$_.FileSystemRights) -band $YAZMA_MASKESI) } | ForEach-Object { $_.IdentityReference.Value } | Select-Object -Unique)
}

# icacls'ı güvenle çalıştırır (PS 5.1: stderr + Stop = sonlandırıcı hata olmasın); çıkış kodunu döndürür
function Icacls([string[]]$argumanlar) {
    $eski = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { & icacls.exe @argumanlar 2>&1 | Out-Null; return $LASTEXITCODE } finally { $ErrorActionPreference = $eski }
}

# Klasörü ÖZEL yapar: devralma kesilir; yalnızca kullanıcı + SYSTEM + Yöneticiler; içindekiler bunu devralır.
# Başarısızsa hata fırlatır (geri dönüş YOK: gevşek izne dönmek açığı geri açardı).
function Klasoru-Ozel-Yap([string]$yol, [string]$sid) {
    if ((Icacls @($yol, '/inheritance:r', '/grant:r', "*${sid}:(OI)(CI)F", '*S-1-5-18:(OI)(CI)F', '*S-1-5-32-544:(OI)(CI)F', '/C', '/Q')) -ne 0) { throw "İzin verilemedi: $yol" }
    if (@(Get-ChildItem -LiteralPath $yol -Force).Count) {
        if ((Icacls @((Join-Path $yol '*'), '/reset', '/T', '/C', '/Q')) -ne 0) { throw "İçerik izinleri ayarlanamadı: $yol" }
    }
    if (Genis-Yazma-Izni $yol) { throw "Klasör hâlâ başkalarına yazılabilir: $yol" }
}

# Üst klasörlerin (sürücü kökü hariç) başkaları tarafından silinmesini/yeniden adlandırılmasını engeller:
# devralınan izinler açık izne çevrilir, geniş grupların izinleri kaldırılır, Users'a OKUMA geri verilir,
# kullanıcıya tam yetki verilir. (Bu klasördeki diğer dosyaları başkaları yine okuyabilir, değiştiremez.)
function Ust-Klasorleri-Koru([string]$yol, [string]$sid) {
    $sonuc = @()
    $ust = Split-Path -Parent $yol
    while ($ust -and (Split-Path -Parent $ust)) {          # kök (C:\, D:\) değilse
        if ($ust -like "$env:USERPROFILE*" -or $ust -like "$env:WINDIR*" -or $ust -like "$env:ProgramFiles*") { break }   # zaten korumalı
        if (Genis-Yazma-Izni $ust) {
            if ((Icacls @($ust, '/inheritance:d', '/C', '/Q')) -ne 0) { throw "Üst klasör korunamadı: $ust" }
            $kaldir = @('/remove:g') + @($GENIS_SIDLER | ForEach-Object { "*$_" })
            if ((Icacls (@($ust) + $kaldir + @('/C', '/Q'))) -ne 0) { throw "Üst klasör korunamadı: $ust" }
            if ((Icacls @($ust, '/grant', "*${sid}:(OI)(CI)F", '*S-1-5-32-545:(OI)(CI)RX', '/C', '/Q')) -ne 0) { throw "Üst klasör korunamadı: $ust" }
            if (Genis-Yazma-Izni $ust) { throw "Üst klasör hâlâ başkalarına yazılabilir: $ust" }
            $sonuc += $ust
        }
        $ust = Split-Path -Parent $ust
    }
    return ,$sonuc
}

# Outlook PST boyut sınırı (HKCU; kim çalıştırırsa onun hesabı). Varsayılanda Outlook PST'ye
# 47,5 GB'tan sonra yazmaz; 49 GB'a kadar dolabilmesi için yükseltilir (yalnızca küçükse).
# Outlook yeniden açılınca geçerli olur. Dönüş: değiştirilen ayarların açıklaması
function Pst-Sinirini-Yukselt {
    $anahtar = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\PST'
    $degisen = @()
    if (-not (Test-Path $anahtar)) { New-Item -Path $anahtar -Force | Out-Null }
    foreach ($ayarAdi in @(@('MaxLargeFileSize', 53760), @('WarnLargeFileSize', 50688))) {
        $mevcut = (Get-ItemProperty -Path $anahtar -Name $ayarAdi[0] -ErrorAction SilentlyContinue).($ayarAdi[0])
        if ($null -eq $mevcut -or [int]$mevcut -lt $ayarAdi[1]) {
            New-ItemProperty -Path $anahtar -Name $ayarAdi[0] -PropertyType DWord -Value $ayarAdi[1] -Force | Out-Null
            $degisen += ('{0} = {1} MB (önceki: {2})' -f $ayarAdi[0], $ayarAdi[1], $(if ($null -eq $mevcut) { 'varsayılan' } else { "$mevcut MB" }))
        }
    }
    return ,$degisen
}
$GOREV_ADI    = 'Outlook Otomatik Yedekleme'
$GUNLER = [ordered]@{
    'Pazartesi' = 'Monday'; 'Salı' = 'Tuesday'; 'Çarşamba' = 'Wednesday'; 'Perşembe' = 'Thursday'
    'Cuma' = 'Friday'; 'Cumartesi' = 'Saturday'; 'Pazar' = 'Sunday'
}
$AYAR_VARSAYILAN = [ordered]@{
    Gun = 'Cuma'; Saat = '17:00'; SaklanacakAy = 0; LimitGB = 49
    # Genel varsayılanlar (yeni kullanıcı): varsayılan hesap, tüm mail klasörleri.
    # Kişiye özel ayarlar yalnızca o kişinin ayarlar.json dosyasında tutulur.
    Hesap = ''; HedefKlasor = ''; DosyaAdi = 'archive'
    HaricKlasorler = @()
    UykudanUyandir = $true
    UyariAdresi = ''
}

# Ayar dosyası kişiye özeldir: Ayarlari-Yaz içine sahibini (etki alanı\kullanıcı) yazar.
# Klasör başka birine kopyalanırsa dosya o kişide "yabancı" sayılır ve kullanılmaz;
# böylece kimse başkasının hesabını/klasörlerini/ayarlarını yanlışlıkla kullanmaz.
$BU_KULLANICI = "$env:USERDOMAIN\$env:USERNAME"

# Dosya bu kullanıcıya aitse $null, başkasına aitse sahibinin adı. Kullanici alanı YOKSA da
# yabancı sayılır (elle yazılmış/eski dosya başka birinin posta kutusunu arşivletmesin).
function Ayar-Sahibi($j) {
    $k = [string]$j.Kullanici
    if (-not $k) { return 'sahibi belirsiz' }
    if ($k -ine $BU_KULLANICI) { return $k }
    return $null
}

# Başka kullanıcıya ait ayarlar.json varsa yedeğe çevirir (KUR.bat / gorev_kur.ps1 kullanır).
# Dönüş: yedek dosyanın yolu ya da $null
function Yabanci-Ayari-Kaldir {
    if (-not (Test-Path -LiteralPath $AYAR_DOSYASI)) { return $null }
    try { $j = Get-Content -LiteralPath $AYAR_DOSYASI -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return $null }
    $sahip = Ayar-Sahibi $j
    if (-not $sahip) { return $null }
    $yedek = "$AYAR_DOSYASI.$(($sahip -replace '[\\/:*?""<>|]', '_')).yedek"
    Move-Item -LiteralPath $AYAR_DOSYASI -Destination $yedek -Force
    return $yedek
}

# ayarlar.json'u okur, eksik alanları varsayılanla tamamlar, değerleri doğrular.
# Hatalı değerde açıklayıcı bir hata fırlatır.
function Ayarlari-Oku {
    $a = [ordered]@{}
    foreach ($k in $AYAR_VARSAYILAN.Keys) { $a[$k] = $AYAR_VARSAYILAN[$k] }
    if (Test-Path -LiteralPath $AYAR_DOSYASI) {
        $metin = Get-Content -LiteralPath $AYAR_DOSYASI -Raw -Encoding UTF8
        # Not Defteri'nde ANSI kaydedilirse Türkçe harfler bozulur (ör. "Arşiv" -> "Ar?iv") ve hariç
        # klasör eşleşmez: o klasör de arşivlenirdi. Bozuk dosya kullanılmaz.
        if ($metin -match [char]0xFFFD) { throw "ayarlar.json'da bozuk karakter var (UTF-8 dışında kaydedilmiş). AYARLAR.bat ile yeniden kaydedin." }
        try { $j = $metin | ConvertFrom-Json }
        catch { throw "ayarlar.json okunamadı (yazım hatası olabilir): $($_.Exception.Message)" }
        $sahip = Ayar-Sahibi $j
        if ($sahip) { throw "ayarlar.json başka bir kullanıcıya ait ($sahip). Bu bilgisayarda KUR.bat'ı çalıştırın; ayarlar bu kullanıcı için sıfırlanır." }
        foreach ($p in $j.PSObject.Properties) { if ($a.Contains($p.Name) -and $null -ne $p.Value) { $a[$p.Name] = $p.Value } }
    }
    $a.Gun = ([string]$a.Gun).Trim()
    $gunBul = $GUNLER.Keys | Where-Object { $_ -ieq $a.Gun } | Select-Object -First 1
    if (-not $gunBul) { throw "ayarlar.json: Gun '$($a.Gun)' tanınmadı. Şunlardan biri olmalı: $($GUNLER.Keys -join ', ')" }
    $a.Gun = $gunBul
    $a.Saat = ([string]$a.Saat).Trim()
    if ($a.Saat -notmatch '^([01]?\d|2[0-3]):[0-5]\d$') { throw "ayarlar.json: Saat '$($a.Saat)' geçersiz. Örnek: 17:00" }
    $a.Saat = $a.Saat.PadLeft(5, '0')
    try { $a.SaklanacakAy = [int]$a.SaklanacakAy } catch { throw "ayarlar.json: SaklanacakAy sayı olmalı (0 = hepsi)" }
    if ($a.SaklanacakAy -lt 0 -or $a.SaklanacakAy -gt 240) { throw "ayarlar.json: SaklanacakAy 0 ile 240 arasında olmalı" }
    try { $a.LimitGB = [double]$a.LimitGB } catch { throw "ayarlar.json: LimitGB sayı olmalı" }
    if ($a.LimitGB -lt 1 -or $a.LimitGB -gt 49 -or $a.LimitGB -ne [math]::Floor($a.LimitGB)) { throw "ayarlar.json: LimitGB 1 ile 49 arasında tam sayı olmalı" }
    $a.LimitGB = [int]$a.LimitGB
    $a.Hesap = ([string]$a.Hesap).Trim()
    $a.HedefKlasor = ([string]$a.HedefKlasor).Trim()
    if ($a.HedefKlasor) {
        # Yalnızca bu bilgisayarın sürücüsünde tam yol (C:\...). Ağ yolu (\\...), göreli yol veya
        # "/" ile yazılmış yol kabul edilmez (Outlook PST'yi ağda desteklemez; yol eşleşmesi bozulur).
        $genis = [Environment]::ExpandEnvironmentVariables($a.HedefKlasor).Replace('/', '\')
        if ($genis -notmatch '^[A-Za-z]:\\') { throw "ayarlar.json: HedefKlasor 'C:\...' biçiminde, bu bilgisayarda bir klasör olmalı (ağ yolu olamaz): $($a.HedefKlasor)" }
        $a.HedefKlasor = [IO.Path]::GetFullPath($genis).TrimEnd('\')
    }
    $a.DosyaAdi = ([string]$a.DosyaAdi).Trim()
    if (-not $a.DosyaAdi -or $a.DosyaAdi -match '[\\/:*?"<>|]') { throw "ayarlar.json: DosyaAdi boş olamaz ve \ / : * ? `" < > | içeremez" }
    # Liste ya da "A; B\C" biçiminde metin kabul edilir
    $a.HaricKlasorler = [string[]]@(@($a.HaricKlasorler) | ForEach-Object { ([string]$_) -split ';' } |
        ForEach-Object { $_.Trim().Trim('\').Trim() } | Where-Object { $_ })
    $u = $a.UykudanUyandir
    if ($u -is [string]) { $u = $u.Trim() -match '^(true|evet|1|e)$' }
    $a.UykudanUyandir = [bool]$u
    $a.UyariAdresi = ([string]$a.UyariAdresi).Trim()
    if ($a.UyariAdresi -and $a.UyariAdresi -ine 'yok') {
        $adresler = @($a.UyariAdresi -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        foreach ($x in $adresler) { if ($x -notmatch '^[^@\s;]+@[^@\s;]+\.[^@\s;]+$') { throw "ayarlar.json: UyariAdresi '$x' geçerli bir e-posta adresi değil (boş = kendi adresiniz, 'yok' = gönderme)" } }
        $a.UyariAdresi = $adresler -join ';'
    }
    return $a
}

# Güç planındaki "Uyandırma zamanlayıcılarına izin ver" (yalnızca okunur, değiştirilmez).
# Dönüş: @{ Prizde = 'açık|kapalı|yalnızca önemli|?'; Pilde = ...; Pil = $true/$false }
function Uyandirma-Durumu {
    $ad = @{ 0 = 'kapalı'; 1 = 'açık'; 2 = 'yalnızca önemli' }
    $s = @{ Prizde = '?'; Pilde = '?'; Pil = $false }
    try {
        $deger = @((powercfg /q SCHEME_CURRENT SUB_SLEEP RTCWAKE) -match '0x[0-9a-fA-F]{8}\s*$' |
            ForEach-Object { [Convert]::ToInt32(($_ -replace '.*0x', ''), 16) })
        if ($deger.Count -ge 2) { $s.Prizde = $ad[$deger[-2]]; $s.Pilde = $ad[$deger[-1]] }
        $s.Pil = [bool](Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue)
    } catch {}
    return $s
}

function Ayarlari-Yaz($a) {
    $o = [ordered]@{ Kullanici = $BU_KULLANICI }
    foreach ($k in $a.Keys) { if ($k -ne 'Kullanici') { $o[$k] = $a[$k] } }
    $json = [pscustomobject]$o | ConvertTo-Json
    Metin-Yaz $AYAR_DOSYASI $json
}

# UTF-8 (BOM'lu) yazar. Dosya gizliyse (bkz. Klasoru-Sadelestir) WriteAllText "erişim reddedildi" verir:
# gizlilik yazarken kaldırılır, sonra geri konur.
function Metin-Yaz([string]$yol, [string]$metin) {
    $f = New-Object IO.FileInfo $yol
    $gizli = $f.Exists -and (($f.Attributes -band [IO.FileAttributes]::Hidden) -ne 0)
    if ($gizli) { $f.Attributes = $f.Attributes -band (-bnot [IO.FileAttributes]::Hidden) }
    try { [IO.File]::WriteAllText($yol, $metin, (New-Object Text.UTF8Encoding $true)) }
    finally { if ($gizli) { $f.Refresh(); $f.Attributes = $f.Attributes -bor [IO.FileAttributes]::Hidden } }
}

# Kullanıcı klasörde yalnızca açacağı dosyaları görsün; diğerleri (betikler, ayarlar.json, loglar ...)
# gizlenir. Çalışmaya etkisi yoktur. Görünenler: .bat dosyaları + belge ve lisans.
# Kurulumda (gorev_kur), her kayıtta ve her arşivlemenin sonunda yeniden uygulanır.
$GORUNUR_DOSYALAR = @('KUR.bat', 'AYARLAR.bat', 'SIMDI_YEDEKLE.bat', 'KALDIR.bat', 'README.md', 'LICENSE')
function Klasoru-Sadelestir([string]$yol) {
    foreach ($o in Get-ChildItem -LiteralPath $yol -Force) {
        $gizli = ($o.Attributes -band [IO.FileAttributes]::Hidden) -ne 0
        $gorunsun = $GORUNUR_DOSYALAR -contains $o.Name
        try {
            if ($gorunsun -and $gizli) { $o.Attributes = $o.Attributes -band (-bnot [IO.FileAttributes]::Hidden) }
            elseif (-not $gorunsun -and -not $gizli) { $o.Attributes = $o.Attributes -bor [IO.FileAttributes]::Hidden }
        } catch {}
    }
}

function Hedef-Klasoru($a) {
    if ($a.HedefKlasor) { return [Environment]::ExpandEnvironmentVariables($a.HedefKlasor) }
    $belgeler = [Environment]::GetFolderPath('MyDocuments')
    # Belgeler OneDrive'a veya ağa yönlendirilmişse PST oraya konmaz (49 GB'lık açık dosya eşitlemede
    # bozulur; Outlook ağdaki PST'yi desteklemez): yerel kullanıcı klasörü kullanılır.
    if ($belgeler -match '\\OneDrive' -or $belgeler -like '\\*' -or -not $belgeler) { return (Join-Path $env:USERPROFILE 'Outlook Dosyaları') }
    return (Join-Path $belgeler 'Outlook Dosyaları')
}

# ---- Arşiv serisi: archive.pst, archive 2.pst / archive2.pst, ... ---------------------------------
# Kural (21.10.2026): dosyalar SIRAYLA dolaşılır; sınıra (LimitGB) en az 2 GB mesafesi olan İLK dosyaya
# yazılır. Yazılan dosya sınıra ulaşınca sıradaki yeri olan dosyaya geçilir; hiçbiri yoksa yeni dosya açılır.
# - Numara boşluklu ("archive 2") ya da boşluksuz ("archive2") olabilir; yeni dosya mevcut düzene uyar.
# - Arada kalmış BOŞ dosyalar (1 MB altı ve kendisinden sonra dolu dosya olan) atlanır.
$ARSIV_ASGARI_BOS = 2GB

# Seri dosyaları sırayla: @{ Yol; Ad; No (numarasız = 0); Bayt; Ayrac (' ' / '') }
function Arsiv-Listesi([string]$klasor, [string]$ad) {
    $liste = @()
    if (Test-Path -LiteralPath $klasor) {
        $kalip = '^' + [regex]::Escape($ad) + '(?:( ?)(\d+))?\.pst$'
        foreach ($d in Get-ChildItem -LiteralPath $klasor -Filter '*.pst' -File) {
            if ($d.Name -match $kalip) {
                $liste += [pscustomobject]@{
                    Yol = $d.FullName; Ad = $d.Name; Bayt = [int64]$d.Length
                    No = $(if ($matches[2]) { [int]$matches[2] } else { 0 }); Ayrac = [string]$matches[1]
                }
            }
        }
    }
    return ,@($liste | Sort-Object No)
}

# Yazılacak dosyanın yolu. $sonra verilirse (sınıra ulaşan dosya) yalnızca ondan SONRAKİLERE bakılır.
function Arsiv-Sec([string]$klasor, [string]$ad, [int64]$limitBayt, [string]$sonra = '') {
    $liste = Arsiv-Listesi $klasor $ad
    $basla = 0
    if ($sonra) { for ($i = 0; $i -lt $liste.Count; $i++) { if ($liste[$i].Yol -ieq $sonra) { $basla = $i + 1 } } }
    for ($i = $basla; $i -lt $liste.Count; $i++) {
        $d = $liste[$i]
        $bosAra = $d.Bayt -lt 1MB -and @($liste | Select-Object -Skip ($i + 1) | Where-Object { $_.Bayt -ge 1MB }).Count -gt 0
        if (-not $bosAra -and $d.Bayt -le ($limitBayt - $ARSIV_ASGARI_BOS)) { return $d.Yol }
    }
    # Yeri olan yok: yeni dosya (numarasız dosya 1 sayılır; ayraç en büyük numaralı dosyadan)
    if (-not $liste.Count) { return (Join-Path $klasor "$ad.pst") }
    $enBuyuk = ($liste | ForEach-Object { [math]::Max(1, $_.No) } | Measure-Object -Maximum).Maximum
    $numarali = @($liste | Where-Object { $_.No -gt 0 } | Sort-Object No)
    $ayrac = if ($numarali.Count) { $numarali[-1].Ayrac } else { ' ' }
    return (Join-Path $klasor ("{0}{1}{2}.pst" -f $ad, $ayrac, ($enBuyuk + 1)))
}

# Ayar penceresi için: dosyalar ve hangisine yazılacağı
# Dönüş: @{ Dosyalar = @(@{ Ad; GB; No }); Aktif = 'archive 2.pst' }
function Arsiv-Durumu($a) {
    $klasor = Hedef-Klasoru $a
    $liste = Arsiv-Listesi $klasor $a.DosyaAdi
    $secilen = Split-Path -Leaf (Arsiv-Sec $klasor $a.DosyaAdi ([int64]($a.LimitGB * 1GB)))
    $var = @($liste | Where-Object { $_.Ad -ieq $secilen }).Count -gt 0
    $aktif = if ($var) { $secilen } elseif (-not $liste.Count) { "$secilen (ilk çalışmada oluşturulur)" } else { "$secilen (sonraki çalışmada açılır)" }
    $dosyalar = @($liste | ForEach-Object { [pscustomobject]@{ Ad = $_.Ad; GB = [math]::Round($_.Bayt / 1GB, 2); No = $_.No } })
    return @{ Dosyalar = $dosyalar; Aktif = $aktif; Klasor = $klasor; AktifAd = $secilen }
}

# Verilen andan itibaren arşiv sınır tarihi: SaklanacakAy = 0 ise o an, değilse N ay öncesinin gün başı.
function Sinir-Tarihi($a, [datetime]$an) {
    if ($a.SaklanacakAy -gt 0) { return $an.Date.AddMonths(-$a.SaklanacakAy) }
    return $an
}

# Görevin tetikleyicisi ayarlardaki gün/saatle aynı mı? (yoksa $false; görev yoksa $null)
function Gorev-Ayarla-Uyumlu($a) {
    $g = Get-ScheduledTask -TaskName $GOREV_ADI -ErrorAction SilentlyContinue
    if (-not $g) { return $null }
    $t = @($g.Triggers)[0]
    $gunBit = @{ Sunday = 1; Monday = 2; Tuesday = 4; Wednesday = 8; Thursday = 16; Friday = 32; Saturday = 64 }[$GUNLER[$a.Gun]]
    $saat = ([datetime]$t.StartBoundary).ToString('HH:mm')
    return ([int]$t.DaysOfWeek -eq $gunBit) -and ($saat -eq $a.Saat) -and ([bool]$g.Settings.WakeToRun -eq $a.UykudanUyandir)
}
