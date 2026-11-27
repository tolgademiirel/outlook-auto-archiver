# 📦 Outlook Auto Archiver

*Outlook için otomatik e-posta arşivleyici · Automatic email archiver for classic Outlook on Windows*

**Posta kutunuz dolmasın, eski maillerinizi hiç uğraşmadan arşivleyin.**

Outlook'taki *Dosya > Araçlar > Eski Öğeleri Temizle (Arşivle)* işini sizin yerinize her hafta otomatik yapan,
**kurulumu tek komut** süren, ek program gerektirmeyen bir Windows otomasyonu.

![Platform](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0078D6)
![PowerShell](https://img.shields.io/badge/PowerShell-5.1-5391FE)
![Outlook](https://img.shields.io/badge/Outlook-klasik%20(masa%C3%BCst%C3%BC)-0A64AD)
![Lisans](https://img.shields.io/badge/lisans-MIT-green)
![Yönetici](https://img.shields.io/badge/y%C3%B6netici%20yetkisi-gerekmez-brightgreen)

---

## İçindekiler
- [Neden?](#neden)
- [Neler yapar?](#neler-yapar)
- [Gereksinimler](#gereksinimler)
- [Kurulum](#kurulum)
- [Kullanım](#kullanım)
- [Ayarlar](#ayarlar)
- [Nasıl çalışır?](#nasıl-çalışır)
- [Uyarı e-postaları](#uyarı-e-postaları)
- [Güvenlik ve gizlilik](#güvenlik-ve-gizlilik)
- [Sık sorulan sorular](#sık-sorulan-sorular)
- [Kaldırma](#kaldırma)
- [Dosyalar](#dosyalar)
- [Lisans](#lisans)

---

## Neden?

Posta kutusu kotası dolunca Outlook mail almayı/göndermeyi durdurur. Outlook'un kendi otomatik arşivlemesi
(AutoArchive) çoğu zaman kapalıdır, kurumsal ilkelerle engellenmiş olabilir veya her bilgisayarda tek tek ayarlanması
gerekir; elle arşivlemek ise hem unutuluyor hem de uzun süre Outlook'u meşgul ediyor.

**Outlook Auto Archiver**, seçtiğiniz gün ve saatte (varsayılan **her Cuma 17:00**) posta kutunuzdaki eski
mailleri **klasör yapısını koruyarak** bilgisayarınızdaki bir arşiv dosyasına (`archive.pst`) taşır.
Arşiv Outlook'un sol panelinde `archive` adıyla görünür; mailleriniz aranabilir ve açılabilir kalır.

## Neler yapar?

| | |
|---|---|
| 🗓️ **Zamanlanmış çalışma** | Haftada bir, seçtiğiniz gün ve saatte. Bilgisayar uykudaysa uyandırabilir, kapalıysa açılınca kaçırılan çalışmayı yapar. |
| 🗂️ **Klasör yapısı korunur** | `Gelen Kutusu\Projeler\2024` arşivde de aynı yerde durur. |
| ⏳ **"Son X ay kalsın"** | İsterseniz son 1, 2, 6… ayın mailleri Outlook'ta kalır; yalnızca daha eskiler arşivlenir. |
| 📏 **49 GB sınırı ve otomatik yeni dosya** | Arşiv dolmak üzereyken `archive 2.pst`, `archive 3.pst`… açılır. Her mailden önce doluluk kontrol edilir, dosya asla sınırı aşmaz. |
| 🛡️ **Akıllı kapsam** | Takvim, Kişiler, Görevler, Taslaklar, Giden Kutusu, Gereksiz E-posta taşınmaz. Hatırlatıcılı ve takip bayraklı mailler posta kutusunda kalır. İstediğiniz klasörleri hariç tutabilirsiniz. |
| 🔁 **Kesintiye dayanıklı** | Arşivleme sırasında Outlook kapanırsa 2 dk bekleyip kaldığı yerden devam eder. Mailler tek tek taşındığı için hiçbir mail kaybolmaz. |
| 👀 **Önce say, sonra taşı** | `SIMDI_YEDEKLE.bat` önce kaç mailin taşınacağını gösterir, onay vermezseniz hiçbir şeye dokunmaz. |
| ✉️ **Renkli uyarı e-postaları** | Bir sorun olursa size (veya belirlediğiniz adrese) ne olduğunu ve ne yapılması gerektiğini anlatan bir e-posta gelir. |
| 🙈 **Görünmez** | Zamanlanmış çalışmada ekranda hiçbir pencere açılmaz; çalışırken bilgisayarın uykuya geçmesini engeller. |
| 🧩 **Ek program yok** | Yalnızca Windows'un kendi PowerShell'i ve Görev Zamanlayıcı'sı. Python, .NET kurulumu, yönetici yetkisi gerekmez. |

## Gereksinimler

- Windows 10 veya 11
- **Klasik Outlook** (Microsoft 365 / Office masaüstü uygulaması) ve içinde kurulu bir posta hesabı
  (Exchange / Microsoft 365, IMAP veya POP)
  > ⚠️ "Yeni Outlook" ve web Outlook'ta çalışmaz; bunlarda otomasyon arayüzü yoktur.
  > Yeni Outlook açıksa, sağ üstteki **Yeni Outlook** anahtarını kapatıp klasik Outlook'a dönebilirsiniz.
- Arşiv için diskte yeterli boş alan

Kurulum sırasında bu gereksinimlerin hepsi otomatik kontrol edilir; eksik varsa ne yapmanız gerektiği yazılır.

## Kurulum

### Yöntem 1 — Tek komutla (önerilen)

1. **Başlat** menüsüne `PowerShell` yazın ve **Windows PowerShell**'i açın (*yönetici olarak açmayın*).
2. Aşağıdaki satırı yapıştırıp **Enter**'a basın:

```powershell
irm https://raw.githubusercontent.com/tolgademiirel/outlook-auto-archiver/main/kurulum.ps1 | iex
```

3. Ön kontrol sonuçlarını okuyun. Açılan ayar penceresinde isterseniz gün/saati değiştirip **Kaydet ve Uygula**'ya basın.

Hepsi bu kadar. Otomasyon `%LOCALAPPDATA%\Outlook Auto Archiver` klasörüne kurulur ve
**Başlat menüsüne** *Outlook Auto Archiver - Ayarlar / Şimdi Yedekle / Kaldır* kısayolları eklenir.

> 💡 Aynı komutu tekrar çalıştırmak otomasyonu **günceller**; ayarlarınız ve loglarınız korunur.

### Yöntem 2 — ZIP indirerek

1. Bu sayfanın üstündeki yeşil **Code** düğmesine, ardından **Download ZIP**'e tıklayın.
2. ZIP'e sağ tıklayıp **Tümünü ayıkla** deyin ve kalıcı, yerel bir klasör seçin (örn. `C:\OutlookAutoArchiver`).
   > OneDrive, ağ klasörü veya *İndirilenler* içindeki geçici bir klasör kullanmayın; ZIP'in içinden çalıştırmayın.
3. Klasördeki **`KUR.bat`**'a **kendi oturumunuzda** çift tıklayın (yönetici gerekmez).

`KUR.bat` sırasıyla şunları yapar:
1. **Ön kontrol**: Windows, PowerShell, klasik Outlook, posta hesabı, Outlook'un yanıt verip vermediği,
   PST'nin şirket ilkesiyle engellenip engellenmediği, arşiv klasörüne yazma izni, boş alan, uyandırma izni…
   Her madde `[TAMAM]`, `[UYARI]` veya `[EKSİK]` olarak yazılır. **Eksik varsa kurulum durur.**
2. **Görev Zamanlayıcı** görevini kurar (her Cuma 17:00, uykudan uyandırma açık).
3. Outlook'un PST boyut sınırını 49 GB'a kadar doldurulabilecek şekilde yükseltir.
4. **Ayar penceresini** açar.

> Kurulumdan sonra klasörü taşımayın; taşırsanız `KUR.bat`'ı yeniden çalıştırın.

## Kullanım

Kurulumdan sonra hiçbir şey yapmanız gerekmez; arşivleme kendi gününde çalışır. Klasörde yalnızca
ihtiyacınız olan dosyalar görünür (diğerleri gizlenir, çalışmaya etkisi yoktur):

| Dosya | Ne zaman? |
|---|---|
| `AYARLAR.bat` | Gün, saat, "son kaç ay kalsın" gibi ayarları değiştirmek için |
| `SIMDI_YEDEKLE.bat` | Beklemeden **hemen** arşivlemek veya **denemek** için. Önce sayar; **E** derseniz arşivler, **H** derseniz hiçbir şey taşınmaz |
| `KALDIR.bat` | Otomatik arşivlemeyi kaldırmak için |
| `KUR.bat` | Yalnızca ilk kurulumda (veya klasörü taşıdıktan sonra) |

Aynı dosyalara **Başlat** menüsüne `Outlook Auto Archiver` yazarak da ulaşabilirsiniz.

## Ayarlar

`AYARLAR.bat` şu pencereyi açar:

| Alan | Anlamı | Varsayılan |
|---|---|---|
| Hangi gün / Saat | Haftada bir hangi gün ve saatte çalışacağı | Cuma 17:00 |
| Uykudan uyandırma | Bilgisayar o saatte uykudaysa uyandırılır | Açık |
| Son kaç ay Outlook'ta kalsın | `0` = hepsi arşivlenir. `2` = son 2 ayın mailleri Outlook'ta kalır | 0 |
| Arşiv dosyası sınırı (GB) | 1–49. Dolunca yeni dosya açılır | 49 |
| Posta kutusu | Arşivlenecek hesap (Outlook'ta görünen adı) | Boş = varsayılan hesap |
| Arşiv klasörü | PST dosyalarının konacağı klasör | `Belgeler\Outlook Dosyaları` |
| Arşiv dosyası adı | `archive` → `archive.pst`, `archive 2.pst` … | archive |
| Arşivlenmeyecek klasörler | `;` ile ayrılır. Örn: `Arşiv; Projeler\Eski` (alt klasörleriyle) | Boş = hepsi |
| Uyarı e-postası | Hata/dikkat e-postalarının gideceği adres. `yok` = gönderme | Boş = kendi adresiniz |

**Kaydet ve Uygula** ayarları `ayarlar.json` dosyasına yazar ve zamanlanmış görevi günceller.
Pencere ayrıca hangi arşiv dosyalarının olduğunu, boyutlarını ve şu an hangisine yazıldığını gösterir.

<details>
<summary><b>ayarlar.json örneği</b> (Not Defteri ile de düzenlenebilir)</summary>

```json
{
    "Kullanici": "BILGISAYAR\\kullanici",
    "Gun": "Cuma",
    "Saat": "17:00",
    "SaklanacakAy": 2,
    "LimitGB": 49,
    "Hesap": "",
    "HedefKlasor": "",
    "DosyaAdi": "archive",
    "UykudanUyandir": true,
    "HaricKlasorler": [ "Arşiv", "Projeler\\Eski" ],
    "UyariAdresi": ""
}
```

Dosya **UTF-8** olarak kaydedilmelidir. Gün/saati elle değiştirdiyseniz sonra `AYARLAR.bat`'ı açıp
**Kaydet ve Uygula**'ya basın. Dosyada sahibinin kullanıcı adı yazar: başka bir kullanıcıya kopyalanırsa
kullanılmaz, böylece kimse yanlışlıkla başkasının ayarıyla çalışmaz.
</details>

## Nasıl çalışır?

```mermaid
flowchart TD
    A[Görev Zamanlayıcı<br/>her Cuma 17:00] --> B[outlook_yedekle.ps1]
    B --> C{ayarlar.json<br/>geçerli mi?}
    C -- hayır --> X[Kırmızı uyarı e-postası]
    C -- evet --> D[Outlook'a bağlan<br/>klasik Outlook COM]
    D --> E[Mail klasörlerini tara<br/>takvim, kişiler, taslaklar... hariç]
    E --> F[Yeri olan arşiv dosyasını seç<br/>archive.pst → archive 2.pst ...]
    F --> G[Sınır tarihinden eski mailleri<br/>tek tek, klasör yapısıyla taşı]
    G --> H{Dosya sınıra<br/>yaklaştı mı?}
    H -- evet --> F
    H -- hayır --> I{Sorun var mı?}
    I -- evet --> Y[Turuncu dikkat e-postası]
    I -- hayır --> Z[Bitti · loglar\calisma.log]
```

- **Hangi dosyaya yazılır?** Aynı serideki dosyalar (`archive.pst`, `archive 2.pst` …) sırayla dolaşılır ve
  sınıra **en az 2 GB** mesafesi olan ilk dosyaya yazılır. Hiçbirinde yer yoksa yeni dosya açılır.
- **Silinmiş Öğeler** de arşivlenir ve PST'nin kendi *Silinmiş Öğeler* klasörüne gider (Outlook'un kendi arşivi gibi).
- **Outlook kapanırsa:** 2 dk sonra yeniden bağlanılır, en fazla 3 kez. Taşınmış mailler tekrar taşınmaz.
- **Aynı anda tek çalışma:** zamanlanmış görev ile `SIMDI_YEDEKLE.bat` çakışırsa ikincisi hiçbir şey yapmadan çıkar.
- **PST ekleme takılmasına karşı:** Outlook'un PST ekleme çağrısı bazen asılı kalabildiği için bu işlem ayrı
  süreçte, zaman aşımı ve 3 deneme hakkıyla yapılır.
- Her çalışmanın kaydı `loglar\calisma.log` dosyasındadır (5 MB'ı geçince devredilir).

## Uyarı e-postaları

Sorun olduğunda Outlook üzerinden sade, renkli bir e-posta gönderilir:

| Renk | Ne zaman? |
|---|---|
| 🔴 **Hata** | Arşivleme yarıda kaldı veya ayar dosyası hatalı. Taşınmamış mailler Outlook'ta durur, veri kaybı yoktur. |
| 🟠 **Dikkat** | Yeni arşiv dosyasına geçildi, bazı mailler taşınamadı, ayar göreve işlenmemiş, uzun süredir başarılı arşivleme yapılmamış veya Outlook'un "çıkarken Silinmiş Öğeleri boşalt" seçeneği açık. |

E-postada **sorunun ne olduğu**, **ne yapılması gerektiği** ve adım adım ✔/✖ durumu yer alır.
Gizlilik için mail konuları, klasör adları ve log satırları e-postaya **eklenmez**.
Varsayılan alıcı kullanıcının kendi adresidir; ayarlardan başka adres (örn. BT sorumlusu) girilebilir veya `yok` yazılarak kapatılabilir.

## Güvenlik ve gizlilik

- **Veriler bilgisayarınızdan çıkmaz.** Hiçbir sunucuya, buluta veya üçüncü tarafa veri gönderilmez.
  Tek dış iletişim, sizin Outlook hesabınızdan size gönderilen uyarı e-postasıdır.
- **Klasör izinleri:** kurulum klasörü yalnızca sizin, SYSTEM'in ve Yöneticilerin erişebileceği şekilde kısıtlanır;
  böylece bilgisayardaki başka bir kullanıcı betikleri değiştirip sizin hesabınızla çalıştıramaz.
  İzin verilemezse görev **kurulmaz**.
- Görev PowerShell'i **tam yoluyla** çalıştırır; klasöre konmuş sahte bir `powershell.exe` çalışmaz.
- **Ağ yolu koruması:** `\\bilgisayar\C$\...` yolundan açılan `KUR.bat` / `AYARLAR.bat` kayıt yapmaz.
- **Ayar dosyası:** sahibi belirsiz, başkasına ait veya bozuk karakterli dosya kullanılmaz. Dosya yoksa
  "her şeyi arşivle" gibi varsayılanlarla çalışılmaz, uyarı verilir.
- Kullanıcı profili dışında seçilen yeni bir arşiv klasörü özel yapılır; mevcut bir klasör başkalarına açıksa uyarı verilir.

> ⚠️ **Arşivleme bir yedek değildir.** Mailler sunucudan bilgisayarınızdaki PST dosyasına **taşınır**.
> Disk arızasında arşiv de kaybolur; PST dosyalarınızı ayrıca (harici disk vb.) yedeklemeniz önerilir.

## Sık sorulan sorular

<details>
<summary><b>Arşivledim ama Outlook'taki kota çubuğu hâlâ dolu görünüyor.</b></summary>

Normaldir. Exchange / Microsoft 365, posta kutusundan çıkarılan mailleri hemen silmez; **Kurtarılabilir Öğeler**
alanında varsayılan olarak **14 gün** tutar ve Outlook'taki kota çubuğu bu alanı da toplama katar. Bu alan asıl
gönderme/alma kotasına sayılmaz. Saklama süresi dolunca sunucu temizler ve çubuk düşer.
*Silinmiş Öğeleri Kurtar > temizle* ile hemen boşaltmak kalıcıdır ve maillerin sunucudaki son kopyasını siler; önerilmez.
</details>

<details>
<summary><b>Bilgisayar ayarlanan saatte kapalıysa ne olur?</b></summary>

Uykudaysa ve *Uykudan uyandırma* açıksa Windows uyandırır (güç planında *Uyandırma zamanlayıcılarına izin ver*
açık olmalı; dizüstülerde çoğu zaman yalnızca prizdeyken açıktır, ayar penceresi bunu turuncu yazıyla gösterir).
Tamamen kapalıysa, açılıp oturum açtığınızda kaçırılan çalışma yapılır.
</details>

<details>
<summary><b>Oturumum kapalıyken çalışır mı?</b></summary>

Hayır. Outlook profiline erişebilmek için görev **oturum açıkken** çalışır; ekranın kilitli olması sorun değildir.
</details>

<details>
<summary><b>Önbelleğe Alınmış Exchange Modu'nda bazı mailler taşınmadı.</b></summary>

Bu modda yalnızca bilgisayara eşitlenmiş mailler görünür (Outlook'un kendi arşivlemesinde de aynıdır).
Outlook > Hesap Ayarları'ndan eşitleme süresini artırabilirsiniz.
</details>

<details>
<summary><b>Arşivdeki maillerimi nasıl görürüm?</b></summary>

Outlook'un sol panelinde `archive` (ve varsa `archive 2` …) adıyla görünür. Klasör yapısı posta kutunuzla aynıdır;
Outlook araması bu dosyaları da kapsar.
</details>

<details>
<summary><b>Şirket bilgisayarında kullanabilir miyim?</b></summary>

Teknik olarak yönetici yetkisi gerekmez. Ancak bazı kurumlar PST kullanımını ilkeyle kapatır (ön kontrol bunu
`[EKSİK] PST izni` olarak gösterir) veya maillerin yerel diske alınmasını yasaklayabilir. Kurum politikanızı
BT ekibinize danışın.
</details>

## Kaldırma

`KALDIR.bat`'a çift tıklayın (veya Başlat menüsünden *Outlook Auto Archiver - Kaldır*). Zamanlanmış görev ve
Başlat menüsü kısayolları silinir. **Arşiv dosyalarınıza (.pst) ve maillerinize dokunulmaz.**
Ardından kurulum klasörünü silebilirsiniz.

## Dosyalar

| Dosya | Görevi |
|---|---|
| `kurulum.ps1` | Tek komutla kurulum/güncelleme (GitHub'dan indirir, `KUR.bat`'ı çalıştırır) |
| `KUR.bat` | Kurulum: ön kontrol + görev + varsayılan ayarlar + ayar penceresi |
| `on_kontrol.ps1` | Kurulum öncesi gereksinim kontrolü; rapor `loglar\on_kontrol.txt` |
| `gorev_kur.ps1` | Görev Zamanlayıcı görevini ve kısayolları kurar (`-Kaldir` siler), PST sınırını yükseltir |
| `AYARLAR.bat` / `ayarlar_formu.ps1` | Ayar penceresi |
| `ayarlar.ps1` | Ayar okuma, doğrulama, yazma ve ortak yardımcılar |
| `outlook_yedekle.ps1` | Asıl iş. `-KuruCalisma` ile hiçbir şey taşımadan sayar |
| `SIMDI_YEDEKLE.bat` / `simdi_yedekle.ps1` | Hemen arşivle: önce sayar, onay ister |
| `pst_ekle.ps1` | PST'yi Outlook'a ekler (ayrı süreçte, zaman aşımıyla) |
| `uyari_gonder.ps1` | Renkli HTML uyarı e-postası |
| `KALDIR.bat` | Görevi ve kısayolları kaldırır |
| `ayarlar.json` | Kişiye özel ayarlar (kurulumda oluşur, repoda yoktur) |
| `loglar\` | Çalışma kayıtları (kurulumda oluşur) |

<details>
<summary><b>Geliştiriciler için</b></summary>

- Tüm `.ps1` dosyaları **UTF-8 (BOM'lu)** ve CRLF olmalıdır; Windows PowerShell 5.1 BOM'suz UTF-8'i ANSI okur ve
  Türkçe karakterler bozulur. `.gitattributes` dönüşümü kapatır.
- Deneme çalışması (hiçbir şey taşımaz):
  ```powershell
  powershell -NoProfile -ExecutionPolicy Bypass -File .\outlook_yedekle.ps1 -KuruCalisma
  ```
- Uyarı e-postası önizlemesi (göndermez):
  ```powershell
  powershell -NoProfile -File .\uyari_gonder.ps1 -Otomasyon "Outlook Auto Archiver" -Test -Onizleme "$PWD\onizleme.html"
  ```
- Test parametreleri: `-SaklanacakAy`, `-LimitGB`, `-Hesap`, `-Hedef`, `-DosyaAdi`, `-UyariGonderme`, `-AsgariBosMB`, `-TestKopma`.
</details>

## Lisans

[MIT](LICENSE) — özgürce kullanabilir, değiştirebilir ve dağıtabilirsiniz. Yazılım "olduğu gibi" sunulur;
kullanmadan önce önemli verilerinizi yedeklemeniz önerilir.
