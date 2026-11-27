# ============================================================
#  Yardımcı: verilen PST dosyasını Outlook'a ekler (yoksa oluşturur).
# ============================================================
#  outlook_yedekle.ps1 bunu AYRI bir süreçte, zaman aşımıyla çalıştırır.
#  Neden: 20.10.2026 testlerinde Namespace.AddStore/AddStoreEx çağrısı bazen
#  hiç dönmeden asılı kaldı (Outlook yanıt veriyordu, pencere de yoktu);
#  aynı çağrı ayrı süreçte tekrar denenince anında çalıştı. Ayrı süreç
#  öldürülebildiği için ana betik sonsuza kadar beklemez.
#
#  Not: Bu dosya UTF-8 (BOM'lu) kaydedilmelidir.
# ============================================================
param([Parameter(Mandatory = $true)][string]$Yol)
$ErrorActionPreference = 'Stop'
try {
    $ns = (New-Object -ComObject Outlook.Application).GetNamespace('MAPI')
    $ns.AddStore($Yol)      # Outlook 2010+ yeni dosyayı Unicode PST olarak oluşturur
    exit 0
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
}
