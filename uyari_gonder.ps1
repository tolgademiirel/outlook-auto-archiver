# ============================================================
#  Ortak hata uyarısı - Outlook ile sade, renkli (HTML) e-posta
# ============================================================
#  Otomasyonun başlatıcısı (.bat/.cmd) hata koduyla biterse bunu çağırır.
#  E-posta, bu makinede oturum açık kullanıcının Outlook hesabından gider.
#  Gönderim sonucu yanındaki uyari_gonder.log dosyasına yazılır; gönderim
#  başarısız olsa bile otomasyonun kendisini etkilemez.
#
#  E-postanın düzeni (tek bakışta anlaşılsın diye):
#    1) Renkli durum şeridi  : kırmızı = hata, turuncu = dikkat, mavi = test
#    2) "Sorun ne?"          : log'dan çıkarılan net hata (kırmızı kutu)
#    3) "Ne yapılmalı?"      : hatanın türüne göre kısa öneri
#    4) Adımlar (varsa)      : ✔ / ✖ renkli kutucuklar
#    5) Bilgiler             : makine, kullanıcı, klasör, zaman
#    6) Son log satırları    : küçük, gri, en altta
#
#  Kullanım:
#    ... -File uyari_gonder.ps1 -Otomasyon "Outlook Otomatik Yedekleme" -Kod 1 -Log "loglar\calisma.log"
#    ... -Otomasyon "X" -Test                      (deneme e-postası)
#    ... -Otomasyon "X" -Sorun "Satır 1|Satır 2"   (sorunu kendisi bildiren otomasyonlar)
#    ... -Adimlar "Müşteri Kartları=ok|Satıcı Kartları=hata"
#    ... -Seviye Dikkat                            (turuncu: çalıştı ama dikkat gereken durum)
#    ... -Onizleme "C:\...\onizleme.html"          (göndermez, HTML'i dosyaya yazar)
#    ... -Kime "bt@ornek.com"                      (boş = Outlook'ta oturum açık kullanıcının kendi adresi)
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir; PowerShell 5.1 BOM'suz
#  UTF-8'i ANSI okur ve Türkçe karakterler bozulur.
# ============================================================
param(
    [Parameter(Mandatory = $true)][string]$Otomasyon,
    [int]$Kod = 1,
    [string]$Log = '',
    [string]$Sorun = '',
    [string]$Adimlar = '',
    [ValidateSet('Hata', 'Dikkat')][string]$Seviye = 'Hata',
    [switch]$Test,
    [string]$Onizleme = '',
    [string]$Kime = ''   # boş = kullanıcının kendi adresi; birden fazla ise ';' ile ayırın
)

$ErrorActionPreference = 'Stop'
$kayit = Join-Path $PSScriptRoot 'uyari_gonder.log'
function Yaz([string]$m) {
    try { Add-Content -LiteralPath $kayit -Encoding UTF8 -Value ('{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $m) } catch {}
}
function Kodla([string]$t) { [System.Net.WebUtility]::HtmlEncode($t) }   # HTML için güvenli metin

# ---- Log'dan sorunu çıkar ----------------------------------------------------
# Öncelik: Python hata satırı (XxxError: ...), sonra ERROR/HATA satırları.
function Sorunu-Bul([string[]]$satirlar) {
    $bulunan = New-Object System.Collections.Generic.List[string]
    for ($i = $satirlar.Count - 1; $i -ge 0 -and $bulunan.Count -lt 3; $i--) {
        $s = $satirlar[$i].Trim()
        if (-not $s) { continue }
        if ($s -match '^(\S+\.)?\w*(Error|Exception)\b.*:\s*\S' -or
            $s -match '\b(ERROR|HATA|BAŞARISIZ|BASARISIZ|GÖNDERİLEMEDİ)\b' -or
            $s -match 'cikis kodu:\s*[1-9]') {
            # zaman damgası ve seviye önekini at
            $s = $s -replace '^\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}[,.\d]*\s+(ERROR|WARNING|INFO)?\s*', ''
            $s = $s -replace '^\s*\[?(HATA|ERROR)\]?\s*[:\-]?\s*', ''
            if ($s.Length -gt 300) { $s = $s.Substring(0, 300) + '…' }
            if (-not ($bulunan | Where-Object { $_ -eq $s })) { $bulunan.Add($s) }
        }
    }
    $dizi = $bulunan.ToArray(); [array]::Reverse($dizi); return $dizi
}

# ---- Hatanın türüne göre "Ne yapılmalı?" ------------------------------------
$oneriler = @(
    @("Outlook'a bağlanılamadı|Outlook çalışma sırasında|yanıt vermedi|0x800706BE|0x800706BA|0x80010108|0x80010001|0x8001010A",
      'Outlook''un açılabildiğini ve hatasız çalıştığını kontrol edin; açık kalmış bir pencere (parola, güncelleme, profil seçimi) Outlook''u bekletiyor olabilir. Kalan mailler sonraki çalışmada taşınır.'),
    @('posta kutusu bulunamadı',
      'AYARLAR.bat''ı açıp Posta kutusu alanını kontrol edin. Boş bırakılırsa Outlook''un varsayılan hesabı kullanılır.'),
    @("Arşiv dosyası Outlook'a eklenemedi|PST",
      'Arşiv klasörüne yazma izni ve diskte boş yer olduğunu kontrol edin. PST kullanımı BT ilkesiyle engellenmiş olabilir (DisablePST).'),
    @('ayarlar\.json|Görev Zamanlayıcı''ya işlenmemiş|bulunamadı \(yazım',
      'AYARLAR.bat''ı açıp ayarları kontrol edin ve "Kaydet ve Uygula"ya basın.'),
    @('disk|not enough space|yeterli alan|yer yok',
      'Diskte yer açın veya AYARLAR.bat''tan başka bir diskte arşiv klasörü seçin.'),
    @('erişim reddedildi|Access.*denied|being used by another process|kullanıldığından|Permission denied',
      'Dosyaya erişilemedi: başka bir program kullanıyor veya izin yok. Outlook''u kapatıp açın; sorun sürerse klasör izinlerini kontrol edin.'),
    @('Son başarılı arşivleme|sonlandırıldı',
      'Bilgisayarın ayarlanan gün ve saatte açık ve oturumun açık olduğundan emin olun. Beklemeden arşivlemek için SIMDI_YEDEKLE.bat''ı çalıştırın.'),
    @('Silinmiş Öğeler klasörlerini boşalt',
      'Outlook > Dosya > Seçenekler > Gelişmiş > "Çıkarken Silinmiş Öğeler klasörlerini boşalt" işaretini kaldırın.'),
    @('başka kullanıcılar da okuyabiliyor',
      'Arşiv klasörünün izinlerini kısıtlayın veya AYARLAR.bat''ta Arşiv klasörü alanını boş bırakın (varsayılan klasör yalnızca size açıktır).')
)
function Oneri-Bul([string[]]$sorunMetni, [string[]]$logMetni) {
    # Her sorun satırı için kendi önerisi (aynı öneri bir kez); hiçbiri tanınmazsa
    # log'un tamamına bakılır, o da olmazsa genel öneri verilir.
    $liste = New-Object System.Collections.Generic.List[string]
    foreach ($s in $sorunMetni) {
        foreach ($o in $oneriler) {
            if ($s -match $o[0]) { if (-not $liste.Contains($o[1])) { $liste.Add($o[1]) }; break }
        }
    }
    if ($liste.Count) { return ,$liste.ToArray() }
    $tum = $logMetni -join "`n"
    foreach ($o in $oneriler) { if ($tum -match $o[0]) { return ,@($o[1]) } }
    return ,@('Ayrıntı için aşağıdaki log satırlarına ve otomasyon klasöründeki log dosyalarına bakın. Hata bir sonraki çalışmada tekrar ederse kalıcıdır ve incelenmelidir.')
}

try {
    $makine = $env:COMPUTERNAME
    $zaman  = Get-Date -Format 'dd.MM.yyyy HH:mm'

    # Log'u oku
    $logSatirlari = @(); $logYolu = ''
    if ($Log) {
        $logYolu = if ([IO.Path]::IsPathRooted($Log)) { $Log } else { Join-Path $PSScriptRoot $Log }
        if (Test-Path -LiteralPath $logYolu) { $logSatirlari = @(Get-Content -LiteralPath $logYolu -Tail 200 -Encoding UTF8) }
    }

    # Sorun satırları
    if ($Test) {
        $sorunlar = @('TEST: Bu bir deneme uyarısıdır, gerçek bir sorun yok.')
    } elseif ($Sorun) {
        $sorunlar = @($Sorun -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    } else {
        $sorunlar = @(Sorunu-Bul $logSatirlari)
        if (-not $sorunlar) { $sorunlar = @("Otomasyon hata koduyla bitti (kod $Kod), log'da belirgin bir hata satırı bulunamadı.") }
    }
    $oneri = if ($Test) { @('Bir şey yapmanıza gerek yok. Bu otomasyon gerçekten hata verirse bu adrese bu görünümde bir e-posta gelecek.') }
             else { @(Oneri-Bul $sorunlar $logSatirlari) }
    $oMadde = if ($oneri.Count -gt 1) { '• ' } else { '' }
    $oneriHtml = ($oneri | ForEach-Object { "<div style='margin:2px 0'>$oMadde$(Kodla $_)</div>" }) -join ''

    # Renkler
    if ($Test)                   { $renk = '#1F6FB2'; $acik = '#E8F1FA'; $ikon = 'ℹ'; $durum = 'TEST'; $baslik = 'Uyarı sistemi denemesi' }
    elseif ($Seviye -eq 'Dikkat'){ $renk = '#C77700'; $acik = '#FFF4E0'; $ikon = '⚠'; $durum = 'DİKKAT'; $baslik = 'Dikkat edilmesi gereken bir durum var' }
    else                         { $renk = '#C62828'; $acik = '#FDECEA'; $ikon = '✖'; $durum = 'HATA'; $baslik = 'Otomasyon çalışırken hata oluştu' }

    $konu = "[$durum] $Otomasyon - $makine - $zaman"

    # Adımlar satırı (✔ / ✖ kutucuklar)
    $adimHtml = ''
    if ($Adimlar) {
        $hucreler = foreach ($a in ($Adimlar -split '\|')) {
            $p = $a -split '=', 2; $ad = $p[0].Trim(); $d = if ($p.Count -gt 1) { $p[1].Trim().ToLower() } else { '' }
            switch ($d) {
                'ok'    { $bg = '#E6F4EA'; $fg = '#1E7B34'; $sim = '✔'; $yazi = 'Tamam' }
                'hata'  { $bg = '#FDECEA'; $fg = '#C62828'; $sim = '✖'; $yazi = 'Hata' }
                default { $bg = '#F1F3F4'; $fg = '#5F6368'; $sim = '–'; $yazi = 'Çalışmadı' }
            }
            "<td style='padding:4px'><table cellpadding='0' cellspacing='0' style='border-collapse:collapse'><tr><td style='background:$bg;border:1px solid $fg;border-radius:6px;padding:10px 16px;font-family:Segoe UI,Arial;font-size:14px;color:$fg'><b style='font-size:18px'>$sim</b>&nbsp; <b>$(Kodla $ad)</b><br><span style='font-size:12px'>$yazi</span></td></tr></table></td>"
        }
        $adimHtml = "<tr><td style='padding:4px 24px 8px 24px'><div style='font-family:Segoe UI,Arial;font-size:13px;color:#5F6368;font-weight:bold;padding:0 4px 4px 4px'>ADIMLAR</div><table cellpadding='0' cellspacing='0'><tr>$($hucreler -join '')</tr></table></td></tr>"
    }

    $madde = if ($sorunlar.Count -gt 1) { '• ' } else { '' }
    $sorunHtml = ($sorunlar | ForEach-Object { "<div style='margin:2px 0'>$madde$(Kodla $_)</div>" }) -join ''
    $bilgi = @(
        @('Otomasyon', $Otomasyon), @('Makine', $makine), @('Kullanıcı', "$env:USERDOMAIN\$env:USERNAME"),
        @('Klasör', $PSScriptRoot), @('Zaman', $zaman)
    )
    if (-not $Test) { $bilgi += ,@('Çıkış kodu', "$Kod") }
    $bilgiHtml = ($bilgi | ForEach-Object { "<tr><td style='padding:3px 12px 3px 0;color:#5F6368;white-space:nowrap'>$(Kodla $_[0])</td><td style='padding:3px 0;color:#202124'>$(Kodla $_[1])</td></tr>" }) -join ''

    $logHtml = ''
    if ($logSatirlari) {
        $son = $logSatirlari | Select-Object -Last 25
        $logHtml = "<tr><td style='padding:8px 24px 20px 24px'><div style='font-family:Segoe UI,Arial;font-size:12px;color:#9AA0A6;padding-bottom:4px'>Son log satırları ($(Kodla $logYolu))</div><div style='font-family:Consolas,monospace;font-size:11px;color:#5F6368;background:#F8F9FA;border:1px solid #E0E0E0;border-radius:4px;padding:8px;white-space:pre-wrap'>$(Kodla ($son -join "`n"))</div></td></tr>"
    }

    $html = @"
<html><head><meta charset='utf-8'></head>
<body style='margin:0;padding:0;background:#F1F3F4'>
<table width='100%' cellpadding='0' cellspacing='0' style='background:#F1F3F4;padding:16px 0'><tr><td align='center'>
<table width='640' cellpadding='0' cellspacing='0' style='background:#FFFFFF;border:1px solid #E0E0E0;border-radius:8px'>
  <tr><td style='background:$renk;padding:18px 24px;border-radius:8px 8px 0 0;font-family:Segoe UI,Arial;color:#FFFFFF'>
    <div style='font-size:13px;letter-spacing:1px;opacity:.9'>$ikon&nbsp; $durum</div>
    <div style='font-size:20px;font-weight:bold;padding-top:4px'>$(Kodla $Otomasyon)</div>
    <div style='font-size:14px;padding-top:2px'>$(Kodla $baslik)</div>
  </td></tr>
  <tr><td style='padding:20px 24px 8px 24px'>
    <div style='font-family:Segoe UI,Arial;font-size:13px;color:#5F6368;font-weight:bold;padding-bottom:6px'>SORUN NE?</div>
    <div style='font-family:Segoe UI,Arial;font-size:15px;color:#202124;background:$acik;border-left:5px solid $renk;padding:12px 14px;border-radius:4px'>$sorunHtml</div>
  </td></tr>
  <tr><td style='padding:12px 24px 8px 24px'>
    <div style='font-family:Segoe UI,Arial;font-size:13px;color:#5F6368;font-weight:bold;padding-bottom:6px'>NE YAPILMALI?</div>
    <div style='font-family:Segoe UI,Arial;font-size:14px;color:#202124;background:#F8F9FA;border-left:5px solid #9AA0A6;padding:12px 14px;border-radius:4px'>$oneriHtml</div>
  </td></tr>
  $adimHtml
  <tr><td style='padding:12px 24px 8px 24px'>
    <div style='font-family:Segoe UI,Arial;font-size:13px;color:#5F6368;font-weight:bold;padding-bottom:6px'>BİLGİLER</div>
    <table cellpadding='0' cellspacing='0' style='font-family:Segoe UI,Arial;font-size:13px'>$bilgiHtml</table>
  </td></tr>
  $logHtml
</table>
<div style='font-family:Segoe UI,Arial;font-size:11px;color:#9AA0A6;padding-top:8px'>Bu e-posta Outlook Otomatik Yedekleme uyarı sistemi tarafından otomatik gönderildi.</div>
</td></tr></table>
</body></html>
"@

    if ($Onizleme) {
        [IO.File]::WriteAllText($Onizleme, $html, (New-Object Text.UTF8Encoding $true))
        Yaz "Önizleme yazıldı: $Onizleme"
        exit 0
    }

    $ol = New-Object -ComObject Outlook.Application
    if (-not $Kime) {
        # Adres verilmediyse: Outlook'ta oturum açık kullanıcının kendi adresi
        # (varsayılan posta kutusunun hesabı; Exchange, Microsoft 365, IMAP ve POP hesaplarında SmtpAddress dolu gelir)
        $ns = $ol.Session
        $varsayilan = $(try { $ns.DefaultStore.StoreID } catch { $null })
        foreach ($hesap in $ns.Accounts) {
            $adr = $(try { [string]$hesap.SmtpAddress } catch { '' })
            if ($adr -match '@' -and (-not $Kime -or $(try { $hesap.DeliveryStore.StoreID -eq $varsayilan } catch { $false }))) { $Kime = $adr }
        }
        if (-not $Kime) { $Kime = $(try { $ns.CurrentUser.AddressEntry.GetExchangeUser().PrimarySmtpAddress } catch { $null }) }
        if (-not $Kime) { throw 'Alıcı adresi bulunamadı (AYARLAR.bat > Uyarı e-postası alanına adres yazın).' }
    }
    $m = $ol.CreateItem(0)          # olMailItem
    $m.To = $Kime
    $m.Subject = $konu
    $m.HTMLBody = $html
    if (-not $Test -and $Seviye -eq 'Hata') { $m.Importance = 2 }   # olImportanceHigh
    $m.Send()
    Yaz "Gönderildi -> $Kime : $konu"
    exit 0
} catch {
    Yaz "GÖNDERİLEMEDİ ($Otomasyon, kod $Kod): $($_.Exception.Message)"
    exit 1
}
