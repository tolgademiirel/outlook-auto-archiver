# ============================================================
#  Outlook Otomatik Yedekleme - ayar penceresi (AYARLAR.bat açar)
# ============================================================
#  ayarlar.json'u gösterir/değiştirir. "Kaydet ve Uygula" dosyayı yazar ve
#  gorev_kur.ps1 ile Görev Zamanlayıcı'yı yeni gün/saate göre günceller.
#  Kaydedilen ayarlar bir sonraki değişikliğe kadar her çalışmada kullanılır.
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir.
# ============================================================
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ayarlar.ps1')
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

function Mesaj([string]$m, [string]$tur = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($m, 'Outlook Otomatik Yedekleme', 'OK', $tur)
}
# PowerShell penceresi gizli olduğu için beklenmeyen bir hata görünmezdi (pencere hiç açılmazdı)
trap { Mesaj "Ayar penceresi açılamadı: $($_.Exception.Message)" 'Error'; exit 1 }

try { $ayar = Ayarlari-Oku }
catch {
    Mesaj "$($_.Exception.Message)`n`nPencere varsayılan değerlerle açılacak; kaydedince dosya düzeltilir." 'Warning'
    $ayar = [ordered]@{}; foreach ($k in $AYAR_VARSAYILAN.Keys) { $ayar[$k] = $AYAR_VARSAYILAN[$k] }
}

$yazi = New-Object System.Drawing.Font('Segoe UI', 10)
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Outlook Otomatik Yedekleme - Ayarlar'
$form.Font = $yazi
$form.FormBorderStyle = 'FixedDialog'; $form.MaximizeBox = $false; $form.MinimizeBox = $false
$form.StartPosition = 'CenterScreen'
$form.ClientSize = New-Object System.Drawing.Size(560, 470)

$y = 16
function Satir([string]$etiket, $kontrol, [string]$ipucu = '') {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $etiket; $l.Location = New-Object System.Drawing.Point(16, ($script:y + 3)); $l.Size = New-Object System.Drawing.Size(190, 22)
    $form.Controls.Add($l)
    $kontrol.Location = New-Object System.Drawing.Point(210, $script:y)
    $form.Controls.Add($kontrol)
    if ($ipucu) {
        $i = New-Object System.Windows.Forms.Label
        $i.Text = $ipucu; $i.ForeColor = [System.Drawing.Color]::DimGray
        $i.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
        $i.Location = New-Object System.Drawing.Point(210, ($script:y + 27)); $i.Size = New-Object System.Drawing.Size(335, 18)
        $form.Controls.Add($i)
        $script:y += 20
    }
    $script:y += 36
}

$cGun = New-Object System.Windows.Forms.ComboBox
$cGun.DropDownStyle = 'DropDownList'; $cGun.Width = 160
foreach ($g in $GUNLER.Keys) { [void]$cGun.Items.Add($g) }
$cGun.SelectedItem = $ayar.Gun
Satir 'Hangi gün:' $cGun 'Her hafta bu gün çalışır.'

$cSaat = New-Object System.Windows.Forms.DateTimePicker
$cSaat.Format = 'Custom'; $cSaat.CustomFormat = 'HH:mm'; $cSaat.ShowUpDown = $true; $cSaat.Width = 80
$cSaat.Value = [datetime]::Today.Add([TimeSpan]::Parse($ayar.Saat))
Satir 'Saat:' $cSaat 'Bilgisayar kapalıysa açıldığında çalışır.'

$cUyan = New-Object System.Windows.Forms.CheckBox
$cUyan.Text = 'Bilgisayar uykudaysa bu saatte uyandır'; $cUyan.AutoSize = $true
$cUyan.Checked = [bool]$ayar.UykudanUyandir
$guc = Uyandirma-Durumu
$gucSorun = ($guc.Prizde -ne 'açık') -or ($guc.Pil -and $guc.Pilde -ne 'açık')
$gucMetni = if (-not $gucSorun) { 'Tamamen kapalı bilgisayar uyandırılamaz; açılınca çalışır.' }
            elseif ($guc.Prizde -eq 'açık') { '⚠ Pildeyken uyandırılamaz; prize takılı olmalı.' }
            else { '⚠ Güç planında uyandırma kapalı; uyandırılamaz.' }
Satir 'Uykudan uyandırma:' $cUyan $gucMetni
if ($gucSorun) { $form.Controls[$form.Controls.Count - 1].ForeColor = [System.Drawing.Color]::DarkOrange }

$cAy = New-Object System.Windows.Forms.NumericUpDown
$cAy.Minimum = 0; $cAy.Maximum = 240; $cAy.Width = 80; $cAy.Value = [decimal][math]::Min(240, [math]::Max(0, [int]$ayar.SaklanacakAy))
Satir "Son kaç ay Outlook'ta kalsın:" $cAy '0 = hepsi arşivlenir. 2 = son 2 ayın mailleri Outlook''ta kalır.'

$cLimit = New-Object System.Windows.Forms.NumericUpDown
$cLimit.Minimum = 1; $cLimit.Maximum = 49; $cLimit.Width = 80; $cLimit.Value = [decimal][math]::Min(49, [math]::Max(1, [math]::Floor([double]$ayar.LimitGB)))
Satir 'Arşiv dosyası sınırı (GB):' $cLimit 'Dolunca "archive 2", "archive 3" ... açılır. En fazla 49.'

$cHesap = New-Object System.Windows.Forms.TextBox
$cHesap.Width = 330; $cHesap.Text = $ayar.Hesap
Satir 'Posta kutusu:' $cHesap 'Boş bırakılırsa Outlook''un varsayılan hesabı.'

$cKlasor = New-Object System.Windows.Forms.TextBox
$cKlasor.Width = 250; $cKlasor.Text = $ayar.HedefKlasor
$bGozat = New-Object System.Windows.Forms.Button
$bGozat.Text = 'Gözat...'; $bGozat.Size = New-Object System.Drawing.Size(76, 26)
$bGozat.Location = New-Object System.Drawing.Point(466, ($y - 1))
$form.Controls.Add($bGozat)
Satir 'Arşiv klasörü:' $cKlasor ("Boş = " + (Hedef-Klasoru @{ HedefKlasor = '' }))
$bGozat.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.SelectedPath = if ($cKlasor.Text) { $cKlasor.Text } else { Hedef-Klasoru @{ HedefKlasor = '' } }
    if ($d.ShowDialog() -eq 'OK') { $cKlasor.Text = $d.SelectedPath }
})

$cAd = New-Object System.Windows.Forms.TextBox
$cAd.Width = 160; $cAd.Text = $ayar.DosyaAdi
Satir 'Arşiv dosyası adı:' $cAd 'Temel ad; dolunca kendiliğinden "archive 2", "archive 3" ... açılır.'

# Arşiv dosyaları: hangileri var, boyutları, hangisine yazılıyor (yalnızca bilgi)
$lArsivBaslik = New-Object System.Windows.Forms.Label
$lArsivBaslik.Text = 'Arşiv dosyaları:'; $lArsivBaslik.Location = New-Object System.Drawing.Point(16, ($y + 3)); $lArsivBaslik.Size = New-Object System.Drawing.Size(190, 22)
$form.Controls.Add($lArsivBaslik)
$lArsiv = New-Object System.Windows.Forms.Label
$lArsiv.Location = New-Object System.Drawing.Point(210, ($y + 3)); $lArsiv.AutoSize = $true; $lArsiv.MaximumSize = New-Object System.Drawing.Size(335, 0)
try {
    $durum = Arsiv-Durumu $ayar
    $satirlar = @($durum.Dosyalar | ForEach-Object {
        $isaret = if ($_.Ad -eq $durum.Aktif) { '   ← şu an buna yazılıyor' } elseif ($_.GB -ge ($ayar.LimitGB - 2)) { '   (dolu)' } else { '' }
        '{0}  {1:N2} GB{2}' -f $_.Ad, $_.GB, $isaret })
    if ($durum.Aktif -notin @($durum.Dosyalar | ForEach-Object Ad)) { $satirlar += "Sıradaki: $($durum.Aktif)" }
    $lArsiv.Text = $satirlar -join "`n"
} catch { $lArsiv.Text = '(okunamadı)' }
$form.Controls.Add($lArsiv)
$y += [math]::Max(36, $lArsiv.GetPreferredSize((New-Object System.Drawing.Size(335, 0))).Height + 16)

$cHaric = New-Object System.Windows.Forms.TextBox
$cHaric.Width = 330; $cHaric.Text = (@($ayar.HaricKlasorler) -join '; ')
Satir 'Arşivlenmeyecek klasörler:' $cHaric '; ile ayırın. Örn: Arşiv; Projeler\Eski'

$cUyari = New-Object System.Windows.Forms.TextBox
$cUyari.Width = 330; $cUyari.Text = [string]$ayar.UyariAdresi
Satir 'Uyarı e-postası:' $cUyari 'Boş = kendi adresiniz. "yok" = gönderme. Birden çok: ; ile.'

# Canlı özet
$lOzet = New-Object System.Windows.Forms.Label
$lOzet.Location = New-Object System.Drawing.Point(16, $y); $lOzet.Size = New-Object System.Drawing.Size(528, 48)
$lOzet.BackColor = [System.Drawing.Color]::FromArgb(232, 241, 250); $lOzet.Padding = New-Object System.Windows.Forms.Padding(6)
$form.Controls.Add($lOzet)
$y += 58

function Sonraki-Calisma {
    $hedefGun = [DayOfWeek]$GUNLER[[string]$cGun.SelectedItem]
    $t = [datetime]::Today.Add($cSaat.Value.TimeOfDay)
    $t = $t.AddSeconds(-$t.Second)
    for ($i = 0; $i -lt 8; $i++) {
        $aday = $t.AddDays($i)
        if ($aday.DayOfWeek -eq $hedefGun -and $aday -gt (Get-Date)) { return $aday }
    }
}
function Ozet-Guncelle {
    $sonraki = Sonraki-Calisma
    $ay = [int]$cAy.Value
    $sinir = if ($ay -gt 0) { $sonraki.Date.AddMonths(-$ay).ToString('dd.MM.yyyy') + ' tarihinden eski' } else { 'o ana kadar gelen tüm' }
    $uyan = if ($cUyan.Checked) { ' Uykudaysa uyandırılır.' } else { '' }
    $lOzet.Text = "Her $($cGun.SelectedItem) $($cSaat.Value.ToString('HH:mm'))'de çalışır.$uyan`nSonraki çalışma $($sonraki.ToString('dd.MM.yyyy HH:mm')): $sinir mailler arşivlenecek."
}
$cGun.Add_SelectedIndexChanged({ Ozet-Guncelle }); $cSaat.Add_ValueChanged({ Ozet-Guncelle }); $cAy.Add_ValueChanged({ Ozet-Guncelle }); $cUyan.Add_CheckedChanged({ Ozet-Guncelle })
Ozet-Guncelle

# Son çalışma bilgisi
$lSon = New-Object System.Windows.Forms.Label
$lSon.Location = New-Object System.Drawing.Point(16, ($y + 6)); $lSon.Size = New-Object System.Drawing.Size(300, 36)
$lSon.ForeColor = [System.Drawing.Color]::DimGray; $lSon.Font = New-Object System.Drawing.Font('Segoe UI', 8.5)
try {
    [void](Get-ScheduledTaskInfo -TaskName $GOREV_ADI -ErrorAction Stop)
    # Zamanlanmış VE SIMDI_YEDEKLE ile yapılan arşivlemeler: outlook_yedekle.ps1 başarıda yazar
    $sb = Join-Path $PSScriptRoot 'loglar\son_basarili.txt'
    $lSon.Text = if (Test-Path -LiteralPath $sb) {
        'Son başarılı arşivleme: ' + ([datetime]::ParseExact((Get-Content -LiteralPath $sb -Raw).Trim(), 'yyyy-MM-dd HH:mm', $null)).ToString('dd.MM.yyyy HH:mm')
    } else { 'Son başarılı arşivleme: henüz yok' }
} catch { $lSon.Text = 'Görev henüz kurulmamış; Kaydet ve Uygula kurar.' }
$form.Controls.Add($lSon)

$bKaydet = New-Object System.Windows.Forms.Button
$bKaydet.Text = 'Kaydet ve Uygula'; $bKaydet.Size = New-Object System.Drawing.Size(140, 32)
$bKaydet.Location = New-Object System.Drawing.Point(322, ($y + 6))
$bKapat = New-Object System.Windows.Forms.Button
$bKapat.Text = 'Kapat'; $bKapat.Size = New-Object System.Drawing.Size(76, 32)
$bKapat.Location = New-Object System.Drawing.Point(468, ($y + 6))
$bKapat.Add_Click({ $form.Close() })
$form.Controls.Add($bKaydet); $form.Controls.Add($bKapat)
$form.AcceptButton = $bKaydet; $form.CancelButton = $bKapat

if ($AG_YOLU) {
    $bKaydet.Enabled = $false
    $lSon.Text = 'Ağ yolundan açıldı: kaydedilemez. Ayarları o bilgisayarda, o kullanıcının oturumunda yapın.'
    $lSon.ForeColor = [System.Drawing.Color]::Firebrick
}
$bKaydet.Add_Click({
    if ($AG_YOLU) { return }
    $yeni = [ordered]@{
        Gun = [string]$cGun.SelectedItem; Saat = $cSaat.Value.ToString('HH:mm'); SaklanacakAy = [int]$cAy.Value
        LimitGB = [int]$cLimit.Value; Hesap = $cHesap.Text.Trim(); HedefKlasor = $cKlasor.Text.Trim(); DosyaAdi = $cAd.Text.Trim()
        UykudanUyandir = [bool]$cUyan.Checked
        UyariAdresi = $cUyari.Text.Trim()
        HaricKlasorler = [string[]]@($cHaric.Text -split ';' | ForEach-Object { $_.Trim().Trim('\') } | Where-Object { $_ })
    }
    $eski = $null
    if (Test-Path -LiteralPath $AYAR_DOSYASI) { $eski = [IO.File]::ReadAllText($AYAR_DOSYASI) }
    try {
        Ayarlari-Yaz $yeni
        [void](Ayarlari-Oku)        # doğrulama
    } catch {
        if ($null -ne $eski) { Metin-Yaz $AYAR_DOSYASI $eski }
        Mesaj "Kaydedilemedi: $($_.Exception.Message)" 'Error'; return
    }
    try {
        & (Join-Path $PSScriptRoot 'gorev_kur.ps1') *> $null
        $sonraki = (Get-ScheduledTaskInfo -TaskName $GOREV_ADI).NextRunTime
        Mesaj "Ayarlar kaydedildi ve uygulandı.`n`nSonraki çalışma: $($sonraki.ToString('dd.MM.yyyy HH:mm'))`nBu ayarlar siz yeniden değiştirene kadar kullanılacak."
        $form.Close()
    } catch {
        Mesaj "Ayarlar kaydedildi ama görev güncellenemedi: $($_.Exception.Message)`n`ngorev_kur.ps1'i elle çalıştırın." 'Error'
    }
})

$form.ClientSize = New-Object System.Drawing.Size(560, ($y + 52))
[void]$form.ShowDialog()
