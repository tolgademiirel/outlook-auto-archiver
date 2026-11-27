# ============================================================
#  Outlook Otomatik Yedekleme (arşivleme)
# ============================================================
#  Görev Zamanlayıcı, ayarlar.json'daki gün ve saatte çalıştırır (varsayılan
#  Cuma 17:00). Ayarlar AYARLAR.bat ile değiştirilir (bkz. ayarlar.ps1).
#
#  Outlook'taki "Dosya > Araçlar > Eski Öğeleri Temizle" (Arşivle) işleminin
#  aynısını Outlook COM ile yapar: ayardaki posta kutusunun mail klasörlerinde,
#  sınır tarihinden eski öğeleri klasör yapısını koruyarak
#  "Belgeler\Outlook Dosyaları\archive.pst" içine taşır. Sınır tarihi:
#  SaklanacakAy = 0 ise çalıştığı an (hepsi), N ise N ay öncesi.
#  archive.pst 49 GB'a ulaşacaksa "archive 2.pst", o da dolunca "archive 3.pst" ...
#  açılır. Doluluk her öğeden önce kontrol edilir; dosya sınırı aşmaz.
#
#  Kapsam: yalnızca mail klasörleri (IPF.Note) ve alt klasörleri; Silinmiş
#  Öğeler dahil (Outlook'un kendi arşivi gibi, PST'nin Silinmiş Öğeler'ine gider;
#  eski sürümün "Silinmiş Öğeler (arşiv)" klasörü varsa içeriği oraya birleştirilir).
#  Dokunulmayanlar: Takvim, Kişiler, Görevler, Notlar, gizli sistem klasörleri,
#  Giden Kutusu, Taslaklar, Eşitleme Sorunları, Gereksiz E-posta ve ayarlardaki
#  HaricKlasorler (varsayılan: Arşiv). Hatırlatıcısı kurulu ya da takip bayrağı
#  açık mailler de tarihi geçse bile posta kutusunda kalır (Silinmiş Öğeler hariç).
#
#  Kullanım:
#    ... -File outlook_yedekle.ps1                  (gerçek çalışma)
#    ... -File outlook_yedekle.ps1 -KuruCalisma     (hiçbir şey taşımaz, sadece sayar)
#    ... -SaklanacakAy 2                            (bu çalışma için ayarın üstüne yazar)
#
#  Outlook çalışma sırasında kapatılır/yeniden başlatılırsa çalışma bırakılmaz: 2 dk sonra
#  yeniden bağlanılıp kalan öğelerle devam edilir (en fazla 3 kez; bkz. "1-3)").
#
#  Hata olursa uyari_gonder.ps1 ile kırmızı (Hata) e-posta; yeni arşiv dosyasına
#  geçildiyse veya bazı öğeler taşınamadıysa turuncu (Dikkat) e-posta gider.
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir; PowerShell 5.1 BOM'suz
#  UTF-8'i ANSI okur ve Türkçe karakterler bozulur.
# ============================================================
param(
    [switch]$KuruCalisma,
    # Aşağıdakiler verilmezse ayarlar.json'dan okunur (testlerde üstüne yazmak için)
    [int]$SaklanacakAy = -1,
    [double]$LimitGB = 0,
    [string]$Hesap = '',
    [string]$Hedef = '',
    [string]$DosyaAdi = '',
    [switch]$UyariGonderme,         # testlerde e-posta atılmasın
    [double]$AsgariBosMB = -1,      # yalnızca test: "yeri var" sayılmak için gereken boş alan (varsayılan 2 GB)
    [switch]$TestKopma              # yalnızca test: ilk klasörden sonra Outlook bağlantısı bir kez kopmuş gibi davranır
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ayarlar.ps1')
$OTOMASYON  = 'Outlook Otomatik Yedekleme'
$logKlasoru = Join-Path $PSScriptRoot 'loglar'
New-Item -ItemType Directory -Force -Path $logKlasoru | Out-Null
$logDosyasi = Join-Path $logKlasoru 'calisma.log'
# Noktalı kullanıcı adlarında (ad.soyad) %TEMP% 8.3 kısa yol (C:\Users\AD~1.SOY\...) gelir; kısa adlar
# kapalı diskte bu yol yoktur ve Add-Type (uyku engelleme) gibi geçici dosya kullanan işler başarısız olur.
# Bu çalışma için var olan bir klasöre (loglar) yönlendirilir.
foreach ($v in 'TEMP', 'TMP') {
    $t = [Environment]::GetEnvironmentVariable($v)
    if (-not $t -or -not [IO.Directory]::Exists($t)) { [Environment]::SetEnvironmentVariable($v, $logKlasoru, 'Process') }
}
# Log sınırsız büyümesin: 5 MB'ı geçince calisma.1.log'a devredilir (öncekinin üzerine)
try { if ((Test-Path -LiteralPath $logDosyasi) -and (Get-Item -LiteralPath $logDosyasi).Length -gt 5MB) {
    Move-Item -LiteralPath $logDosyasi -Destination (Join-Path $logKlasoru 'calisma.1.log') -Force } } catch {}
$sonBasari = Join-Path $logKlasoru 'son_basarili.txt'

function Yaz([string]$m, [string]$seviye = 'INFO') {
    $s = '{0:yyyy-MM-dd HH:mm:ss}  {1,-5}  {2}' -f (Get-Date), $seviye, $m
    Write-Host $s
    try { Add-Content -LiteralPath $logDosyasi -Encoding UTF8 -Value $s } catch {}
}

$PR_CONTAINER_CLASS = 'http://schemas.microsoft.com/mapi/proptag/0x3613001F'
$PR_ATTR_HIDDEN     = 'http://schemas.microsoft.com/mapi/proptag/0x10F4000B'

# Adım durumları (uyarı e-postasındaki ✔/✖ kutucuklar)
$adimlar = [ordered]@{ 'Ayarlar' = ''; 'Outlook bağlantısı' = ''; 'Arşiv dosyası' = ''; 'Taşıma' = '' }
function Adim-Metni { ($adimlar.Keys | ForEach-Object { "$_=$($adimlar[$_])" }) -join '|' }

function Uyari([string]$seviye, [string[]]$sorunlar, [int]$kod) {
    if ($KuruCalisma -or $UyariGonderme) { Yaz "(Uyarı e-postası atlanıyor: $seviye)"; return }
    $betik = Join-Path $PSScriptRoot 'uyari_gonder.ps1'
    try {
        # GİZLİLİK: -Log verilmez. Log; klasör adlarını, hesabı ve yolları içerir ve e-posta başka bir
        # adrese (ör. BT sorumlusu, UyariAdresi ayarı) gidebilir. Sorun metni yeterli; ayrıntı yerel logda.
        if ($script:uyariAdresi -ieq 'yok') { Yaz "(Uyarı e-postası kapalı - UyariAdresi = yok: $seviye)"; return }
        & $betik -Otomasyon $OTOMASYON -Kod $kod -Log '' -Sorun ($sorunlar -join '|') `
                 -Seviye $seviye -Adimlar (Adim-Metni) -Kime $script:uyariAdresi | Out-Null
    } catch { Yaz "Uyarı e-postası gönderilemedi: $($_.Exception.Message)" 'HATA' }
}

# ---- PST dosyaları: hangi dosyaya yazılacağı ayarlar.ps1 Arsiv-Sec kuralıyla belirlenir ---------
# (yeri olan ilk dosya; o dolunca sıradaki yeri olan; yoksa yeni: archive.pst, archive 2.pst / archive2.pst ...)
function Boyut([string]$yol) { if (Test-Path -LiteralPath $yol) { (Get-Item -LiteralPath $yol).Length } else { [int64]0 } }
function GB([int64]$b) { '{0:N2} GB' -f ($b / 1GB) }
function Ad([string]$yol) { Split-Path -Leaf $yol }

# Yazılan dosya sınıra ulaştı: sıradaki yeri olan dosyaya (ya da yeni dosyaya) geç
function Sonraki-Arsive-Gec([string]$neden) {
    $eski = $script:aktifYol
    $script:aktifYol = Arsiv-Sec $Hedef $DosyaAdi $limitBayt $eski
    $yeniMi = -not (Test-Path -LiteralPath $script:aktifYol)
    $m = "$(Ad $eski) $neden; $(if ($yeniMi) { 'yeni arşiv' } else { 'yeri olan mevcut arşiv' }) $(Ad $script:aktifYol) ile devam edildi."
    Yaz $m; $gecisler.Add($m)
    $script:pst = Pst-Bagla $script:aktifYol
}

# Profildeki erişilebilir veri dosyaları. Ulaşılamayan bir posta kutusu/veri dosyası ("Sunucu
# kullanılamıyor") foreach ile gezerken tüm listeyi bozar; bu yüzden tek tek alınır, bozuk olan atlanır.
function Storelar {
    $liste = New-Object System.Collections.Generic.List[object]
    $n = $(try { [int]$ns.Stores.Count } catch { if (Outlook-Koptu $_) { throw }; 0 })
    for ($i = 1; $i -le $n; $i++) {
        try { $liste.Add($ns.Stores.Item($i)) } catch { if (Outlook-Koptu $_) { throw } }
    }
    return ,$liste
}

function Store-Bul([string]$yol) {
    $tam = [IO.Path]::GetFullPath($yol)
    foreach ($s in (Storelar)) {
        $fp = $(try { $s.FilePath } catch { $null })
        if ($fp -and ([IO.Path]::GetFullPath($fp) -ieq $tam)) { return $s }
    }
    return $null
}

# PST'yi Outlook'a bağlar (yoksa oluşturur) ve Store nesnesini döndürür.
function Pst-Bagla([string]$yol) {
    $store = Store-Bul $yol
    if (-not $store) {
        $yeni = -not (Test-Path -LiteralPath $yol)
        # AddStore bazen hiç dönmeden asılı kalıyor (bkz. pst_ekle.ps1); bu yüzden
        # ayrı süreçte, 2 dk zaman aşımıyla ve 3 deneme hakkıyla eklenir.
        $yardimci = Join-Path $PSScriptRoot 'pst_ekle.ps1'
        for ($deneme = 1; $deneme -le 3 -and -not $store; $deneme++) {
            # -NoNewWindow: yeni pencere açmaz, bu sürecin (görevde görünmez) konsolunu kullanır
            $p = Start-Process powershell.exe -PassThru -NoNewWindow -ArgumentList @(
                '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', "`"$yardimci`"", '-Yol', "`"$yol`"")
            $null = $p.Handle   # bilinen PowerShell tuhaflığı: Handle'a dokunulmazsa ExitCode boş gelir
            if (-not $p.WaitForExit(120000)) {
                try { $p.Kill() } catch {}
                Yaz "Arşiv dosyası eklenirken Outlook yanıt vermedi (deneme $deneme/3): $yol" 'UYARI'
            } elseif ($p.ExitCode -ne 0) {
                Yaz "Arşiv dosyası eklenemedi (deneme $deneme/3, kod $($p.ExitCode)): $yol" 'UYARI'
            }
            Start-Sleep -Seconds 3
            $store = Store-Bul $yol
            if (-not $store -and $deneme -lt 3) { Start-Sleep -Seconds 30 }
        }
        if (-not $store) { throw "Arşiv dosyası Outlook'a eklenemedi (3 deneme): $yol" }
        if ($yeni) {
            try { $store.GetRootFolder().Name = [IO.Path]::GetFileNameWithoutExtension($yol) } catch {}
            Yaz "Yeni arşiv dosyası oluşturuldu: $yol"
        } else { Yaz "Arşiv dosyası Outlook'a bağlandı: $yol" }
    }
    return $store
}

# Kaynak klasör yolunun ("Gelen Kutusu\Alt") PST'deki karşılığı; yoksa oluşturur.
# Posta kutusunun Silinmiş Öğeler'i (ve alt klasörleri) PST'nin KENDİ Silinmiş Öğeler'ine gider.
# Outlook'ta "Çıkarken Silinmiş Öğeler klasörlerini boşalt" açılırsa PST'deki bu klasör de her
# kapanışta kalıcı boşalır: her çalışma bu seçeneğe bakar, açıksa uyarır (bkz. Bosaltma-Acik).
$hedefOnbellek = @{}
function Hedef-Klasor($store, [string[]]$yol) {
    $anahtar = $store.FilePath + '|' + ($yol -join '\')
    if ($hedefOnbellek.ContainsKey($anahtar)) { return $hedefOnbellek[$anahtar] }
    $f = $store.GetRootFolder()
    if ($silinmisAd -and $yol.Count -and $yol[0] -eq $silinmisAd) {
        $d = $(try { $store.GetDefaultFolder(3) } catch { $null })      # 3 = olFolderDeletedItems
        if ($d) { $f = $d; $yol = [string[]]@($yol | Select-Object -Skip 1) }
    }
    foreach ($ad in $yol) {
        $bulunan = $null
        foreach ($a in $f.Folders) { if ($a.Name -eq $ad) { $bulunan = $a; break } }
        if (-not $bulunan) { $bulunan = $f.Folders.Add($ad, 6) }   # 6 = olFolderInbox (mail klasörü)
        $f = $bulunan
    }
    $hedefOnbellek[$anahtar] = $f
    return $f
}

# ---- Eski sürümün "Silinmiş Öğeler (arşiv)" klasörü ------------------------------
# Önceki sürüm silinmiş öğeleri PST'de ayrı bir "Silinmiş Öğeler (arşiv)" klasörüne yazıyordu.
# Outlook'a bağlı PST'lerde bu klasör varsa içeriği (alt klasörleriyle) PST'nin kendi Silinmiş
# Öğeler'ine taşınır; tamamen boşalan eski klasör kaldırılır. Taşınamayan öğe kalırsa klasöre
# dokunulmaz, sonraki çalışmada tekrar denenir.
function Oge-Sayisi($f) {
    $n = [int]$f.Items.Count
    foreach ($a in $f.Folders) { $n += Oge-Sayisi $a }
    return $n
}

function Klasor-Birlestir($kaynak, $hedef) {
    $n = 0
    $ids = New-Object System.Collections.Generic.List[string]
    $t = $kaynak.GetTable()
    while (-not $t.EndOfTable) { $ids.Add([string]$t.GetNextRow().Item('EntryID')) }
    foreach ($eid in $ids) {
        $o = $null; $y = $null
        try { $o = $ns.GetItemFromID($eid, $kaynak.StoreID); $y = $o.Move($hedef); $n++ }
        catch { if (Outlook-Koptu $_) { throw }; Yaz "Eski silinmiş öğe taşınamadı: $($_.Exception.Message)" 'UYARI' }
        finally { Birak $y; Birak $o }
    }
    foreach ($alt in @($kaynak.Folders)) {
        $ayni = $null
        foreach ($h in $hedef.Folders) { if ($h.Name -eq $alt.Name) { $ayni = $h; break } }
        if ($ayni) { $n += Klasor-Birlestir $alt $ayni }
        else { $sayi = Oge-Sayisi $alt; $alt.MoveTo($hedef); $n += $sayi }
    }
    return $n
}

function Eski-Silinmisleri-Birlestir([switch]$Say) {
    if (-not $silinmisAd) { return }
    $eskiAd = "$silinmisAd (arşiv)"
    foreach ($s in (Storelar)) {
        $fp = $(try { $s.FilePath } catch { $null })
        if (-not $fp -or $fp -notlike '*.pst') { continue }
        $eski = $null
        try { foreach ($a in $s.GetRootFolder().Folders) { if ($a.Name -eq $eskiAd) { $eski = $a; break } } }
        catch { if (Outlook-Koptu $_) { throw }; continue }   # açılamayan PST (taşınmış/bozuk) atlanır
        if (-not $eski) { continue }
        $dosya = Split-Path $fp -Leaf
        if ($Say) { Yaz ("{0}: eski '{1}' klasöründeki {2} öğe PST'nin '{3}' klasörüne taşınacak" -f $dosya, $eskiAd, (Oge-Sayisi $eski), $silinmisAd); continue }
        try {
            $silinmis = $s.GetDefaultFolder(3)
            $n = Klasor-Birlestir $eski $silinmis
            if ((Oge-Sayisi $eski) -gt 0) { Yaz "${dosya}: eski '$eskiAd' klasöründe taşınamayan öğeler kaldı; klasör sonraki çalışmada tekrar denenecek." 'UYARI'; continue }
            # Boş klasör silinince önce PST'nin Silinmiş Öğeler'ine düşer; orada da boşsa kalıcı kaldırılır (içinde veri yok)
            $eski.Delete()
            foreach ($a in @($silinmis.Folders)) { if ($a.Name -eq $eskiAd -and (Oge-Sayisi $a) -eq 0) { $a.Delete(); break } }
            Yaz "${dosya}: eski '$eskiAd' klasöründeki $n öğe PST'nin '$silinmisAd' klasörüne taşındı, boşalan klasör kaldırıldı."
        } catch {
            if (Outlook-Koptu $_) { throw }
            Yaz "${dosya}: eski '$eskiAd' klasörü birleştirilemedi: $($_.Exception.Message)" 'UYARI'
        }
    }
}

# Outlook'ta "Çıkarken Silinmiş Öğeler klasörlerini boşalt" açık mı (kullanıcı ayarı veya grup ilkesi)
function Bosaltma-Acik {
    foreach ($k in 'HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\Preferences', 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Preferences') {
        $v = (Get-ItemProperty -Path $k -Name EmptyTrash -ErrorAction SilentlyContinue).EmptyTrash
        if ($null -ne $v) { return ($v -eq 1) }
    }
    return $false
}

# ---- Kaynak klasörler ----------------------------------------------------------
function Ozellik($f, [string]$etiket) { try { $f.PropertyAccessor.GetProperty($etiket) } catch { $null } }

$kaynaklar = New-Object System.Collections.Generic.List[object]
function Klasorleri-Topla($klasor, [string[]]$yol) {
    foreach ($alt in $klasor.Folders) {
        if ($haric.ContainsKey($alt.EntryID)) { continue }               # alt klasörleriyle birlikte atlanır
        if ((Ozellik $alt $PR_ATTR_HIDDEN) -eq $true) { continue }       # gizli sistem klasörleri
        $sinif = Ozellik $alt $PR_CONTAINER_CLASS
        $mail = ($sinif -eq 'IPF.Note') -or ((-not $sinif) -and $alt.DefaultItemType -eq 0)
        if (-not $mail) { continue }                                     # takvim, kişiler, RSS ...
        $altYol = [string[]]($yol + $alt.Name)
        $yolMetni = $altYol -join '\'
        if ($haricYollar -contains $yolMetni) { $haricBulunan[$yolMetni.ToLowerInvariant()] = 1; continue }    # ayarlardaki hariç klasörler (alt klasörleriyle)
        $kaynaklar.Add([pscustomobject]@{ Klasor = $alt; Yol = $altYol })
        Klasorleri-Topla $alt $altYol
    }
}

# Klasörde sınır tarihinden eski öğelerin EntryID listesi (Table ile hızlı).
# Hatırlatıcısı kurulu ya da takip bayrağı açık (tamamlanmamış) öğeler taşınmaz: arşiv PST'sinde
# hatırlatıcılar çalışmaz ve Yapılacaklar listesinden düşerler. Silinmiş Öğeler'de bu ayrım yapılmaz
# (orada hatırlatıcı zaten çalışmaz). Atlananların sayısı $script:atlananHatirlatici'ya eklenir.
$PR_HATIRLATICI = 'http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/8503000B'
$PR_BAYRAK      = 'http://schemas.microsoft.com/mapi/proptag/0x10900003'
$script:atlananHatirlatici = 0
function Tasinacaklar($klasor, [bool]$hatirlaticiKoru = $true) {
    $ids = New-Object System.Collections.Generic.List[string]
    $t = $klasor.GetTable()
    $t.Columns.Add('ReceivedTime') | Out-Null
    if ($hatirlaticiKoru) { $t.Columns.Add($PR_HATIRLATICI) | Out-Null; $t.Columns.Add($PR_BAYRAK) | Out-Null }
    while (-not $t.EndOfTable) {
        $r = $t.GetNextRow()
        $tarih = $r.Item('ReceivedTime')
        # Alınma tarihi olmayan öğeler (taslak vb.) için son değişiklik tarihi
        if ($tarih -isnot [datetime] -or $tarih.Year -ge 4000) { $tarih = $r.Item('LastModificationTime') }
        if ($tarih -is [datetime] -and $tarih -lt $sinir) {
            if ($hatirlaticiKoru -and ($r.Item($PR_HATIRLATICI) -eq $true -or $r.Item($PR_BAYRAK) -eq 2)) { $script:atlananHatirlatici++; continue }
            $ids.Add([string]$r.Item('EntryID'))
        }
    }
    return ,$ids
}

function Birak($o) { if ($o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} } }

# Outlook kapandı / yeniden başladı / çöktü ya da meşgul: COM çağrısı RPC hatasıyla döner.
# 0x800706BE çağrı başarısız, 0x800706BA sunucu yok, 0x80010108 bağlantı koptu,
# 0x80010001 / 0x8001010A Outlook meşgul (açık bir iletişim kutusu vb.). PowerShell COM
# hatalarını sarmaladığı için iç hatalara da bakılır.
$KOPMA_KODLARI = @(0x800706BE, 0x800706BA, 0x80010108, 0x80010001, 0x8001010A)
function Outlook-Koptu($hata) {
    $e = if ($hata -is [Management.Automation.ErrorRecord]) { $hata.Exception } else { $hata }
    while ($e) {
        if ($KOPMA_KODLARI -contains $e.HResult) { return $true }
        if ($e.Message -match '0x800706BE|0x800706BA|0x80010108|0x80010001|0x8001010A') { return $true }
        $e = $e.InnerException
    }
    return $false
}

# ================================================================================
# Aynı anda tek çalışma: zamanlanmış görev ile SIMDI_YEDEKLE.bat çakışırsa ikincisi
# hiçbir şey yapmadan çıkar (kilit süreç bitince kendiliğinden bırakılır).
$kilit = New-Object System.Threading.Mutex($false, 'Local\OutlookOtomatikYedekleme')
$kilitAlindi = $false
try { $kilitAlindi = $kilit.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $kilitAlindi = $true }
if (-not $kilitAlindi) {
    Yaz 'Başka bir arşivleme zaten çalışıyor; bu çalışma atlandı.' 'UYARI'
    exit 2      # 2 = atlandı (SIMDI_YEDEKLE "tamamlandı" demesin)
}

$baslangic = Get-Date
Yaz ('=' * 70)
$tasinan = 0; $hatali = 0; $gecisler = New-Object System.Collections.Generic.List[string]
$hataOrnekleri = New-Object System.Collections.Generic.List[string]
$ayarUyarisi = $null
$script:uyariAdresi = ''   # ayarlar okunamazsa uyarı kullanıcının kendi adresine gider
try {
    # Uykudan uyandırıldıysa Windows birkaç dk sonra yeniden uyutabilir; çalışma süresince
    # uyumasın (ES_CONTINUOUS | ES_SYSTEM_REQUIRED). Süreç bitince istek kendiliğinden kalkar.
    try {
        Add-Type -Namespace OtomatikYedekleme -Name Guc -MemberDefinition '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint esFlags);'
        [void][OtomatikYedekleme.Guc]::SetThreadExecutionState([uint32]'0x80000001')
    } catch { Yaz "Uyku engellenemedi (önemli değil): $($_.Exception.Message)" 'UYARI' }

    # ---- 0) Ayarlar (ayarlar.json; komut satırı parametreleri testler için üstün gelir) ----
    # Dosya yoksa varsayılanlarla ÇALIŞILMAZ: varsayılan "hepsini arşivle, hariç klasör yok"tur;
    # kullanıcının "son 2 ay kalsın", "Arşiv hariç" gibi seçimleri sessizce kaybolurdu.
    if (-not (Test-Path -LiteralPath $AYAR_DOSYASI)) { throw "ayarlar.json bulunamadı ($AYAR_DOSYASI). AYARLAR.bat'ı açıp ayarları kaydedin (yeni kurulumda KUR.bat oluşturur)." }
    $ayar = Ayarlari-Oku
    $script:uyariAdresi = [string]$ayar.UyariAdresi
    if ($SaklanacakAy -ge 0) { $ayar.SaklanacakAy = $SaklanacakAy }
    if ($LimitGB -gt 0)      { $ayar.LimitGB = $LimitGB }
    if ($Hesap)              { $ayar.Hesap = $Hesap }
    if ($Hedef)              { $ayar.HedefKlasor = $Hedef }
    if ($DosyaAdi)           { $ayar.DosyaAdi = $DosyaAdi }
    $LimitGB = $ayar.LimitGB; $Hesap = $ayar.Hesap; $Hedef = Hedef-Klasoru $ayar; $DosyaAdi = $ayar.DosyaAdi
    $limitBayt = [int64]($LimitGB * 1GB)
    if ($AsgariBosMB -ge 0) { $ARSIV_ASGARI_BOS = [int64]($AsgariBosMB * 1MB) }
    $sinir = Sinir-Tarihi $ayar $baslangic
    $adimlar['Ayarlar'] = 'ok'
    if (-not $KuruCalisma) {
        try { foreach ($x in (Pst-Sinirini-Yukselt)) { Yaz "PST sınırı yükseltildi (Outlook yeniden açılınca geçerli): $x" } }
        catch { Yaz "PST sınırı ayarlanamadı: $($_.Exception.Message)" 'UYARI' }
    }
    $saklama = if ($ayar.SaklanacakAy -gt 0) { "son $($ayar.SaklanacakAy) ay Outlook'ta kalır" } else { 'hepsi' }
    Yaz ("BAŞLADI{0} - {1} tarihinden eski mailler arşivlenecek ({2}; limit {3} GB; ayar: her {4} {5})" -f `
         ($(if ($KuruCalisma) { ' (KURU ÇALIŞMA: hiçbir şey taşınmaz)' } else { '' })), $sinir.ToString('dd.MM.yyyy HH:mm'),
         $saklama, $LimitGB, $ayar.Gun, ($ayar.Saat + $(if ($ayar.UykudanUyandir) { ', uykudan uyandırır' } else { '' })))
    if ((Gorev-Ayarla-Uyumlu $ayar) -eq $false) {
        $ayarUyarisi = "ayarlar.json'daki gün/saat ($($ayar.Gun) $($ayar.Saat)) Görev Zamanlayıcı'ya işlenmemiş. AYARLAR.bat'ı açıp 'Kaydet ve Uygula'ya basın."
        Yaz $ayarUyarisi 'UYARI'
    }
    # Arşivlenen silinmiş öğeler PST'nin Silinmiş Öğeler'inde durur: Outlook her kapanışta onu boşaltıyorsa bildir
    if (Bosaltma-Acik) {
        $m = "Outlook'ta 'Çıkarken Silinmiş Öğeler klasörlerini boşalt' seçeneği açık: arşiv dosyasındaki Silinmiş Öğeler de Outlook her kapandığında kalıcı olarak boşalır. Dosya > Seçenekler > Gelişmiş'ten kapatın."
        $ayarUyarisi = (@($ayarUyarisi, $m) | Where-Object { $_ }) -join ' '
        Yaz $m 'UYARI'
    }
    # Uzun süre başarılı çalışma olmadıysa (bilgisayar hep kapalıydı, görev çalışamadı ...) bildir
    $gecikmeUyarisi = $null
    if (-not $KuruCalisma -and (Test-Path -LiteralPath $sonBasari)) {
        try {
            $son = [datetime]::ParseExact((Get-Content -LiteralPath $sonBasari -Raw).Trim(), 'yyyy-MM-dd HH:mm', $null)
            if (((Get-Date) - $son).TotalDays -gt 15) {
                $gecikmeUyarisi = "Son başarılı arşivleme $($son.ToString('dd.MM.yyyy HH:mm')) tarihindeydi ($([int]((Get-Date) - $son).TotalDays) gün önce). Aradaki çalışmalar yapılamamış olabilir."
                Yaz $gecikmeUyarisi 'UYARI'
            }
        } catch {}
    }
    # Önceki zamanlanmış çalışma takılıp 12 saat sınırında Windows tarafından sonlandırıldıysa
    # (0x41306) o çalışma e-posta atamamıştır: şimdi, işe başlamadan bildir.
    if (-not $KuruCalisma) {
        try {
            $bilgi = Get-ScheduledTaskInfo -TaskName $GOREV_ADI -ErrorAction Stop
            if ($bilgi.LastTaskResult -eq 0x41306) {
                $m = "Önceki çalışma ($($bilgi.LastRunTime.ToString('dd.MM.yyyy HH:mm'))) bitmeden Windows tarafından sonlandırıldı (12 saat sınırı; Outlook yanıt vermemiş olabilir)."
                Yaz $m 'UYARI'
                if (-not $gecikmeUyarisi) { $gecikmeUyarisi = $m } else { $gecikmeUyarisi = "$gecikmeUyarisi $m" }
            }
        } catch {}
    }
    # Gecikme/sonlandırma uyarısı HEMEN gönderilir: bu çalışma da takılırsa sonda gönderilemezdi
    if ($gecikmeUyarisi) { Uyari 'Dikkat' @($gecikmeUyarisi) 0; $gecikmeUyarisi = $null }

    # ---- 1-3) Outlook'a bağlan, arşiv dosyasını seç, taşı -------------------------
    # Outlook çalışma sırasında kapatılır, yeniden başlatılır veya çökerse COM bağlantısı
    # kopar (0x800706BE vb.). Çalışma bırakılmaz: 2 dk beklenir, yeniden bağlanılır (Outlook
    # kapalıysa arka planda açılır) ve klasörler baştan taranır. Taşınmış öğeler artık posta
    # kutusunda olmadığı için tekrar taşınmaz; kalanlarla devam edilir. Öğeler tek tek
    # taşındığından kopma anında bir öğe ya posta kutusunda ya arşivde kalır, kaybolmaz.
    # Oturum kapanırsa Windows bu süreci de sonlandırır; kalanlar sonraki çalışmada taşınır.
    $KOPMA_HAKKI = 3; $kopmaSayisi = 0
    while ($true) {
        try {
            if ($KuruCalisma) { $tasinan = 0 }   # kuru çalışmada sayım her turda baştan
            $script:atlananHatirlatici = 0       # yeniden bağlanınca klasörler baştan taranır
            # ---- 1) Outlook ------------------------------------------------------------
            $ol = $null
            for ($deneme = 1; $deneme -le 3 -and -not $ol; $deneme++) {
                try { $ol = New-Object -ComObject Outlook.Application }
                catch {
                    Yaz "Outlook'a bağlanılamadı (deneme $deneme/3): $($_.Exception.Message)" 'UYARI'
                    if ($deneme -lt 3) { Start-Sleep -Seconds 30 } else { throw "Outlook'a bağlanılamadı: $($_.Exception.Message)" }
                }
            }
            $ns = $ol.GetNamespace('MAPI')
            $kaynakStore = $null
            if ($Hesap) { foreach ($s in (Storelar)) { if ($(try { $s.DisplayName } catch { '' }) -ieq $Hesap) { $kaynakStore = $s; break } } }
            else        { $kaynakStore = $ns.DefaultStore; Yaz "Hesap ayarı boş, varsayılan posta kutusu kullanılıyor: $($kaynakStore.DisplayName)" }
            if (-not $kaynakStore) { throw "Outlook'ta '$Hesap' posta kutusu bulunamadı. AYARLAR.bat'tan hesap adını kontrol edin." }
            $adimlar['Outlook bağlantısı'] = 'ok'

            # Arşivlenmeyecek varsayılan klasörler: Giden Kutusu, Taslaklar, Eşitleme Sorunları, Gereksiz E-posta
            $haric = @{}
            foreach ($id in 4, 16, 20, 23) {
                try { $d = $kaynakStore.GetDefaultFolder($id); $haric[$d.EntryID] = $d.Name } catch {}
            }
            $silinmisAd = $(try { $kaynakStore.GetDefaultFolder(3).Name } catch { $null })   # Silinmiş Öğeler (bkz. Hedef-Klasor)
            $haricYollar = @($ayar.HaricKlasorler)
            $haricBulunan = @{}
            Klasorleri-Topla $kaynakStore.GetRootFolder() ([string[]]@())
            Yaz ("{0} mail klasörü taranacak (hariç: {1}{2})" -f $kaynaklar.Count, (($haric.Values | Sort-Object) -join ', '),
                 $(if ($haricYollar.Count) { '; ayardan: ' + ($haricYollar -join ', ') } else { '' }))
            # Ayardaki hariç klasör posta kutusunda bulunamadıysa (yazım hatası, klasör adı değişmiş):
            # o klasör korunmuyor olabilir -> bildir.
            $eslesmeyen = @($haricYollar | Where-Object { -not $haricBulunan.ContainsKey($_.ToLowerInvariant()) })
            if ($eslesmeyen.Count -and $kopmaSayisi -eq 0) {
                $ayarUyarisi = (@($ayarUyarisi) + "Arşivlenmeyecek klasörlerden $($eslesmeyen.Count) tanesi posta kutusunda bulunamadı (yazım veya klasör adı değişmiş olabilir); AYARLAR.bat'tan kontrol edin." | Where-Object { $_ }) -join ' '
                Yaz "Hariç klasör bulunamadı: $($eslesmeyen -join ', ')" 'UYARI'
            }

            # ---- 2) Arşiv dosyası --------------------------------------------------------
            # Yeri olan ilk dosya (sınıra en az 2 GB mesafe); yoksa yeni dosya (bkz. ayarlar.ps1 Arsiv-Sec)
            $aktifYol = Arsiv-Sec $Hedef $DosyaAdi $limitBayt
            $seri = Arsiv-Listesi $Hedef $DosyaAdi
            if ($seri.Count) { Yaz ("Arşiv serisi: " + (($seri | ForEach-Object { '{0} {1}' -f $_.Ad, (GB $_.Bayt) }) -join ', ')) }
            Yaz ("Aktif arşiv: {0} ({1})" -f $aktifYol, $(if (Test-Path -LiteralPath $aktifYol) { "şu an $(GB (Boyut $aktifYol))" } else { 'yeni açılacak' }))
            $pst = $null
            if (-not $KuruCalisma) {
                # PST tüm posta kutusunu içerir: arşiv klasörünü başka yerel kullanıcılar okuyamamalı.
                # Yeni oluşturulan klasör özel yapılır; kullanıcı profili dışındaki mevcut bir klasör
                # başkalarına açıksa bildirilir (kullanıcının seçtiği klasörün izinleri zorla değiştirilmez).
                $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
                if (-not (Test-Path -LiteralPath $Hedef)) {
                    New-Item -ItemType Directory -Force -Path $Hedef | Out-Null
                    if ($Hedef -notlike "$env:USERPROFILE*") {
                        try { Klasoru-Ozel-Yap $Hedef $sid; Yaz "Arşiv klasörü oluşturuldu ve özel yapıldı: $Hedef" }
                        catch { Yaz "Arşiv klasörü özel yapılamadı: $($_.Exception.Message)" 'UYARI' }
                    }
                } elseif ($Hedef -notlike "$env:USERPROFILE*") {
                    $acik = @((Get-Acl -LiteralPath $Hedef).GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]) |
                        Where-Object { $_.AccessControlType -eq 'Allow' -and $GENIS_SIDLER -contains $_.IdentityReference.Value -and (([int]$_.FileSystemRights) -band 0x80000001) })
                    if ($acik.Count -and $kopmaSayisi -eq 0) {
                        $m = "Arşiv klasörünü bu bilgisayardaki başka kullanıcılar da okuyabiliyor (PST'ler tüm postaları içerir). Klasör izinlerini kısıtlayın veya AYARLAR.bat'ta Arşiv klasörü alanını boş bırakın."
                        $ayarUyarisi = (@($ayarUyarisi, $m) | Where-Object { $_ }) -join ' '
                        Yaz $m 'UYARI'
                    }
                }
                $pst = Pst-Bagla $aktifYol
            }
            $adimlar['Arşiv dosyası'] = 'ok'
            # Eski sürümün ayrı 'Silinmiş Öğeler (arşiv)' klasörü varsa PST'nin Silinmiş Öğeler'ine birleştirilir
            if ($KuruCalisma) { Eski-Silinmisleri-Birlestir -Say } else { Eski-Silinmisleri-Birlestir }

            # ---- 3) Taşıma ---------------------------------------------------------------
            foreach ($k in $kaynaklar) {
                if ($TestKopma -and $kopmaSayisi -eq 0 -and $tasinan -gt 0) {
                    throw (New-Object Runtime.InteropServices.COMException('Test: uzaktan işlem çağrısı başarısız (0x800706BE)', [int]0x800706BE))
                }
                $ad = $k.Yol -join '\'
                $ids = Tasinacaklar $k.Klasor (-not ($silinmisAd -and $k.Yol.Count -and $k.Yol[0] -eq $silinmisAd))
                if ($ids.Count -eq 0) { continue }
                if ($KuruCalisma) { Yaz ("{0}: {1} öğe taşınacak" -f $ad, $ids.Count); $tasinan += $ids.Count; continue }

                $hedefKlasor = Hedef-Klasor $pst $k.Yol
                $buKlasor = 0
                foreach ($eid in $ids) {
                    $oge = $null; $yeni = $null
                    try {
                        $oge = $ns.GetItemFromID($eid, $kaynakStore.StoreID)
                        # Doluluk kontrolü HER öğeden önce: dosya + bu öğe sınırı aşacaksa önce yeni arşive geç
                        $ogeBoyut = [int64]$(try { $oge.Size } catch { 0 })
                        $simdiki = Boyut $aktifYol
                        if ($simdiki -gt 0 -and ($simdiki + $ogeBoyut) -ge $limitBayt) {
                            Sonraki-Arsive-Gec "$LimitGB GB sınırına ulaştı ($(GB $simdiki))"
                            $hedefKlasor = Hedef-Klasor $pst $k.Yol
                        }
                        try { $yeni = $oge.Move($hedefKlasor) }
                        catch {
                            if (Outlook-Koptu $_) { throw }   # Outlook kapandı: dosya dolmadı, yeni arşive geçilmez
                            # PST dosya boyutu sınırına takıldıysa yeni arşive geçip bir kez daha dene
                            # Yalnızca dosya gerçekten sınıra yakınsa (>%90) yeni arşive geçilir. Hata metnine
                            # bakılmaz (Türkçe/İngilizce metin değişebilir; "successfully", "disk full" gibi
                            # yanlış eşleşmeler eskiden yarım dosyayı bırakıp yeni arşiv açtırabiliyordu).
                            if ((Boyut $aktifYol) -lt [int64]($limitBayt * 0.9)) { throw }
                            Sonraki-Arsive-Gec "daha fazla öğe kabul etmiyor ($(GB (Boyut $aktifYol)))"
                            $hedefKlasor = Hedef-Klasor $pst $k.Yol
                            $yeni = $oge.Move($hedefKlasor)
                        }
                        $buKlasor++; $tasinan++
                    } catch {
                        if (Outlook-Koptu $_) { throw }   # öğe hatası değil: kalan öğeler tek tek "taşınamadı" sayılmasın, yeniden bağlanılır
                        if ($_.Exception.Message -like "Arşiv dosyası Outlook'a eklenemedi*") { throw }   # yeni arşiv açılamadı: devam etmenin anlamı yok
                        $hataMesaji = $_.Exception.Message
                        # Sayımdan sonra kullanıcı silmiş/taşımışsa (MAPI_E_NOT_FOUND) hata sayılmaz
                        if (-not $oge -and $hataMesaji -match '8004010F|bulunamad|not found|could not be found') { continue }
                        $hatali++
                        # GİZLİLİK: mail konusu log'a ve uyarı e-postasına YAZILMAZ (e-posta başka bir
                        # adrese gidebilir); yalnızca klasör ve tarih.
                        $tarih = $(try { $oge.ReceivedTime.ToString('dd.MM.yyyy HH:mm') } catch { '?' })
                        $msg = "${ad}: bir öğe (alınma $tarih) taşınamadı: $hataMesaji"
                        Yaz $msg 'UYARI'
                        # E-postaya klasör adı da gitmez (klasör adları da kişisel olabilir); yalnızca tarih ve hata
                        if ($hataOrnekleri.Count -lt 3) { $hataOrnekleri.Add("Bir öğe (alınma $tarih) taşınamadı: $hataMesaji") }
                        if ($hatali -ge 50 -and $tasinan -eq 0) { throw "Hiçbir öğe taşınamıyor (ilk 50 öğe hata verdi). Son hata: $hataMesaji" }
                    } finally { Birak $yeni; Birak $oge }
                }
                Yaz ("{0}: {1}/{2} öğe taşındı" -f $ad, $buKlasor, $ids.Count)
            }
            $adimlar['Taşıma'] = if ($hatali -gt 0) { 'hata' } else { 'ok' }
            break
        } catch {
            if (-not (Outlook-Koptu $_) -or $kopmaSayisi -ge $KOPMA_HAKKI) { throw }
            $kopmaSayisi++
            Yaz "Outlook bağlantısı koptu (Outlook kapatıldı, yeniden başlatıldı veya yanıt vermiyor): $($_.Exception.Message). 2 dk sonra yeniden bağlanılıp kalan öğelerle devam edilecek (deneme $kopmaSayisi/$KOPMA_HAKKI)." 'UYARI'
            foreach ($o in @($pst, $kaynakStore, $ns, $ol)) { Birak $o }
            $pst = $null; $kaynakStore = $null; $ns = $null; $ol = $null
            $hedefOnbellek.Clear(); $kaynaklar.Clear()
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            Start-Sleep -Seconds 120
        }
    }

    $sure = (Get-Date) - $baslangic
    $ozet = if ($KuruCalisma) { "KURU ÇALIŞMA BİTTİ: toplam $tasinan öğe taşınacaktı" } else { "BİTTİ: $tasinan öğe taşındı, $hatali öğe taşınamadı" }
    if ($kopmaSayisi) { $ozet += " (Outlook bağlantısı $kopmaSayisi kez koptu, yeniden bağlanılıp devam edildi)" }
    if ($script:atlananHatirlatici) { Yaz "Hatırlatıcılı / takip bayraklı $($script:atlananHatirlatici) eski öğe posta kutusunda bırakıldı (hatırlatıcılar arşivde çalışmaz)" }
    Yaz ("{0} - aktif arşiv {1} ({2}) - süre {3:hh\:mm\:ss}" -f $ozet, $aktifYol, (GB (Boyut $aktifYol)), $sure)

    # Dikkat e-postası: yeni arşive geçildiyse, bazı öğeler taşınamadıysa veya ayar uygulanmamışsa
    $dikkat = New-Object System.Collections.Generic.List[string]
    if ($ayarUyarisi) { $dikkat.Add($ayarUyarisi) }
    if ($gecikmeUyarisi) { $dikkat.Add($gecikmeUyarisi) }
    if (-not $KuruCalisma -and -not $UyariGonderme) { try { Set-Content -LiteralPath $sonBasari -Value (Get-Date -Format 'yyyy-MM-dd HH:mm') -Encoding ASCII } catch {} }
    foreach ($g in $gecisler) { $dikkat.Add($g) }
    if ($hatali -gt 0) {
        $dikkat.Add("$hatali öğe taşınamadı ($tasinan öğe başarıyla arşivlendi). Taşınamayanlar Outlook'ta duruyor; bir sonraki çalışmada tekrar denenecek.")
        foreach ($h in $hataOrnekleri) { $dikkat.Add($h) }
    }
    if ($dikkat.Count) { Uyari 'Dikkat' $dikkat.ToArray() 0 }
    try { Klasoru-Sadelestir $PSScriptRoot } catch {}   # yeni oluşan dosyalar (uyari_gonder.log ...) da gizlensin
    exit 0
} catch {
    $mesaj = $_.Exception.Message
    Yaz "HATA: $mesaj" 'HATA'
    Yaz "Konum: $($_.InvocationInfo.PositionMessage -replace '\s+', ' ')" 'HATA'
    foreach ($a in @($adimlar.Keys)) { if (-not $adimlar[$a]) { $adimlar[$a] = 'hata'; break } }
    $neden = if (Outlook-Koptu $_) { "Outlook çalışma sırasında kapandı veya yanıt vermedi; $KOPMA_HAKKI kez yeniden bağlanılmaya çalışıldı ($mesaj)" } else { $mesaj }
    Uyari 'Hata' @("Outlook arşivleme yarıda kaldı: $neden", "Bu çalışmada $tasinan öğe arşive taşınmıştı; kalanlar Outlook'ta duruyor, veri kaybı yok. Sonraki çalışmada kaldığı yerden devam edilir.") 1
    try { Klasoru-Sadelestir $PSScriptRoot } catch {}
    exit 1
}
