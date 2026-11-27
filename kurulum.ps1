# ============================================================
#  Outlook Otomatik Yedekleme - tek komutla kurulum / guncelleme
# ============================================================
#  PowerShell penceresine yapistirin (yonetici GEREKMEZ):
#
#    irm https://raw.githubusercontent.com/tolgademiirel/outlook-otomatik-yedekleme/main/kurulum.ps1 | iex
#
#  Ne yapar?
#    1) GitHub'dan son surumu indirir.
#    2) %LOCALAPPDATA%\Outlook Otomatik Yedekleme klasorune kopyalar.
#       (Guncellemede ayarlar.json ve loglar korunur; yalnizca program dosyalari yenilenir.)
#    3) KUR.bat'i calistirir: on kontrol, zamanlanmis gorev, Baslat menusu
#       kisayollari ve ayar penceresi.
#
#  Farkli klasore kurmak icin once:  $env:OYP_HEDEF = 'C:\OutlookYedekleme'
#
#  Not: Bu dosya bilerek yalnizca ASCII karakter icerir ("irm | iex" ile
#  indirilirken kodlama sorunu olmasin diye).
# ============================================================
& {
    $ErrorActionPreference = 'Stop'
    $repo  = 'tolgademiirel/outlook-otomatik-yedekleme'
    $dal   = 'main'
    $hedef = if ($env:OYP_HEDEF) { $env:OYP_HEDEF } else { Join-Path $env:LOCALAPPDATA 'Outlook Otomatik Yedekleme' }
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

    Write-Host ''
    Write-Host '============================================================' -ForegroundColor Cyan
    Write-Host '  Outlook Otomatik Yedekleme - Kurulum' -ForegroundColor Cyan
    Write-Host '============================================================' -ForegroundColor Cyan
    Write-Host "Kaynak : https://github.com/$repo"
    Write-Host "Hedef  : $hedef"
    Write-Host ''

    # %TEMP% kullanilmaz: noktali kullanici adlarinda 8.3 kisa yol olarak gelip bulunamayabilir
    $gecici = Join-Path $env:LOCALAPPDATA ('oyp_kurulum_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Force -Path $gecici | Out-Null
    try {
        $zip = Join-Path $gecici 'paket.zip'
        Write-Host 'Indiriliyor...' -ForegroundColor Gray
        Invoke-WebRequest -UseBasicParsing -Uri "https://github.com/$repo/archive/refs/heads/$dal.zip" -OutFile $zip
        Expand-Archive -LiteralPath $zip -DestinationPath $gecici -Force
        $kaynak = Get-ChildItem -LiteralPath $gecici -Directory | Select-Object -First 1
        if (-not $kaynak -or -not (Test-Path -LiteralPath (Join-Path $kaynak.FullName 'KUR.bat'))) { throw 'Indirilen paket beklenen dosyalari icermiyor.' }

        New-Item -ItemType Directory -Force -Path $hedef | Out-Null
        $sayi = 0
        foreach ($d in Get-ChildItem -LiteralPath $kaynak.FullName -File -Force) {
            if ($d.Name -like '.*') { continue }                  # .gitignore, .gitattributes
            $t = Join-Path $hedef $d.Name
            if (Test-Path -LiteralPath $t) {                      # kurulu surumde dosyalar gizli olabilir
                $i = Get-Item -LiteralPath $t -Force
                $i.Attributes = $i.Attributes -band (-bnot ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::ReadOnly))
            }
            Copy-Item -LiteralPath $d.FullName -Destination $t -Force
            $sayi++
        }
        Get-ChildItem -LiteralPath $hedef -File -Force | Unblock-File -ErrorAction SilentlyContinue
        Write-Host "$sayi dosya kopyalandi." -ForegroundColor Green
    } finally {
        Remove-Item -LiteralPath $gecici -Recurse -Force -ErrorAction SilentlyContinue
    }

    Write-Host ''
    Write-Host 'Kurulum baslatiliyor (KUR.bat)...' -ForegroundColor Cyan
    $kur = Join-Path $hedef 'KUR.bat'
    Start-Process -FilePath "$env:WINDIR\System32\cmd.exe" -ArgumentList '/c', "`"$kur`"" -WorkingDirectory $hedef -NoNewWindow -Wait
}
